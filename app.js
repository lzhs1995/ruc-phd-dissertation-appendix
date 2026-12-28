/* ==========================================================================
   Online Appendix Query & Management System (Entry 2) — Zero-Dependency Engine
   Covers: 531 Word Tables + 7 Ch5 Excel Sheets (7,644 Rows) + 192 Main-Text Pointers
   ========================================================================== */
(function () {
  "use strict";

  var MERGED_PDF_REL = "./files/2019000725_卢瑞鹏_子代的夫妻关系对代际关系的影响研究_附录_Word与Excel全量合集_带目录.pdf";
  var CH5_XLSX_REL = "./files/2019000725_卢瑞鹏_子代的夫妻关系对代际关系的影响研究_附录_第五章Excel表01至07.xlsx";

  var state = {
    catalog: null,
    items: [],
    proseMap: {},
    itemById: {},
    citations: [],
    shardCache: {},
    query: "",
    activeTab: "all",
    currentResults: [],
    disambiguation: null,
    searchMode: "browse",
    listPage: 1,
    listPageSize: 25,
    expandedIds: {},
    sigOnlyMap: {},
    excelState: {},
    revChapter: "all",
    revFilter: "",
    revOpen: false
  };

  function escapeHtml(str) {
    return String(str == null ? "" : str)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function showToast(msg) {
    var el = document.getElementById("toastMsg");
    if (!el) return;
    el.textContent = msg;
    el.classList.add("show");
    clearTimeout(showToast._timer);
    showToast._timer = setTimeout(function () {
      el.classList.remove("show");
    }, 2200);
  }

  /* ------------------------------------------------------------------------
     4-Layer Smart Query Engine (Mirrors verify_appendix_portal_192_pointers.py)
     ------------------------------------------------------------------------ */
  var FW_CHARS = "０１２３４５６７８９ＡＢＣＤＥＦＧＨＩＪＫＬＭＮＯＰＱＲＳＴＵＶＷＸＹＺａｂｃｄｅｆｇｈｉｊｋｌｍｎｏｐｑｒｓｔｕｖｗｘｙｚ．－—–～";
  var HW_CHARS = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz.---~";

  function cleanQuery(raw) {
    var q = String(raw || "").trim();
    q = q.replace(/\s*[（(](?:跨章同名演示|区间展开)[)）]\s*$/, "");
    var out = "";
    for (var i = 0; i < q.length; i++) {
      var idx = FW_CHARS.indexOf(q[i]);
      out += idx >= 0 ? HW_CHARS[idx] : q[i];
    }
    return out.trim();
  }

  function filterByTab(list, tab, explicitCh) {
    if (explicitCh != null) {
      return list.filter(function (it) { return it.chapter === explicitCh; });
    }
    if (tab && tab !== "all") {
      return list.filter(function (it) { return it.tab_key === tab; });
    }
    return list.slice();
  }

  function resolveSingleToken(tokenRaw, tab) {
    var q = cleanQuery(tokenRaw);
    if (!q) {
      return { hits: filterByTab(state.items, tab, null), isCode: true };
    }

    var explicitCh = null;
    if (q.indexOf("第四章") >= 0 || q.indexOf("第4章") >= 0) explicitCh = 4;
    else if (q.indexOf("第五章") >= 0 || q.indexOf("第5章") >= 0) explicitCh = 5;
    else if (q.indexOf("第六章") >= 0 || q.indexOf("第6章") >= 0) explicitCh = 6;
    else if (q.indexOf("第七章") >= 0 || q.indexOf("第7章") >= 0) explicitCh = 7;

    var qNs = q.replace(/\s+/g, "");
    var preferCh7 = qNs.indexOf("附表") === 0 && qNs.toUpperCase().indexOf("附表A5") !== 0;
    var m;

    // Layer 3A: Ch6 range e.g. A6.7-A6.10, 附录表A6.11-A6.14, A6.1-A6.6
    m = qNs.match(/^(?:第六章)?(?:独立)?(?:附录表|附表|表|附录)?A6[.\-](\d+)[a-zA-Z]?(?:[-~至到])(?:附录表|附表|表|附录)?(?:A6[.\-])?(\d+)[a-zA-Z]?$/i);
    if (m) {
      var n1 = parseInt(m[1], 10), n2 = parseInt(m[2], 10);
      if (n1 > n2) { var t0 = n1; n1 = n2; n2 = t0; }
      var hits6 = state.items.filter(function (it) {
        if (it.chapter !== 6 || it.kind !== "word") return false;
        var mn = it.code_base.match(/^A6\.(\d+)/);
        if (!mn) return false;
        var v = parseInt(mn[1], 10);
        return v >= n1 && v <= n2;
      });
      return { hits: filterByTab(hits6, tab, explicitCh), isCode: true };
    }

    // Layer 3B: Ch5 sub-table range e.g. A5.5-1至A5.5-8, 附录表A5.6-1至表A5.6-32
    m = qNs.match(/^(?:第五章)?(?:独立)?(?:附录表|附表|表|附录)?A5[.\-](\d+)[.\-](\d+)(?:[-~至到])(?:附录表|附表|表|附录)?(?:A5[.\-]\1[.\-])?(\d+)$/i);
    if (m) {
      var secN = parseInt(m[1], 10), k1 = parseInt(m[2], 10), k2 = parseInt(m[3], 10);
      if (k1 > k2) { var t1 = k1; k1 = k2; k2 = t1; }
      var set5 = {};
      for (var k = k1; k <= k2; k++) set5["A5." + secN + "-" + k] = true;
      var hits5r = state.items.filter(function (it) {
        return it.chapter === 5 && set5[it.code_base];
      });
      return { hits: filterByTab(hits5r, tab, explicitCh), isCode: true };
    }

    // Layer 3C: Ch4 / Ch7 lettered table range e.g. 表A-1至表A-3, 附录表B-5至表B-10
    m = qNs.match(/^(?:第[四七47]章)?(?:独立)?(?:附录表|附表|表|附录)?([A-Ga-g])[.\-](\d+)(?:[-~至到])(?:附录表|附表|表|附录)?(?:[A-Ga-g][.\-])?(\d+)$/);
    if (m) {
      var letR = m[1].toUpperCase();
      var r1 = parseInt(m[2], 10), r2 = parseInt(m[3], 10);
      if (r1 > r2) { var t2 = r1; r1 = r2; r2 = t2; }
      var set47 = {};
      for (var r = r1; r <= r2; r++) set47[letR + "-" + r] = true;
      var hits47 = state.items.filter(function (it) {
        return (it.chapter === 4 || it.chapter === 7) && set47[it.code_base];
      });
      hits47 = filterByTab(hits47, tab, explicitCh);
      if (preferCh7) {
        hits47.sort(function (a, b) {
          var pa = a.chapter === 7 ? 0 : 1;
          var pb = b.chapter === 7 ? 0 : 1;
          return pa !== pb ? pa - pb : a.tbl_index - b.tbl_index;
        });
      }
      return { hits: hits47, isCode: true };
    }

    // Layer 3D: Section range e.g. 附录C至附录F
    m = qNs.match(/^(?:第[四七47]章)?(?:独立)?附录([A-Ga-g])(?:[-~至到])(?:附录)?([A-Ga-g])$/);
    if (m) {
      var c1 = m[1].toUpperCase().charCodeAt(0), c2 = m[2].toUpperCase().charCodeAt(0);
      if (c1 > c2) { var tc = c1; c1 = c2; c2 = tc; }
      var secSet = {};
      for (var cc = c1; cc <= c2; cc++) secSet["附录" + String.fromCharCode(cc)] = true;
      var hitsSecR = state.items.filter(function (it) {
        return (it.chapter === 4 || it.chapter === 7) && secSet[it.section_code];
      });
      Object.keys(state.proseMap).forEach(function (pid) {
        var ps = state.proseMap[pid];
        if ((ps.chapter === 4 || ps.chapter === 7) && secSet[ps.section_code]) {
          hitsSecR.push(ps);
        }
      });
      return { hits: filterByTab(hitsSecR, tab, explicitCh), isCode: true };
    }

    // Layer 3E: Excel range e.g. Excel表01-07
    m = qNs.match(/^(?:第五章)?(?:电子附表)?EXCEL(?:表)?0?([1-7])(?:[-~至到])(?:EXCEL(?:表)?)?0?([1-7])$/i);
    if (m) {
      var e1 = parseInt(m[1], 10), e2 = parseInt(m[2], 10);
      if (e1 > e2) { var te = e1; e1 = e2; e2 = te; }
      var eSet = {};
      for (var ei = e1; ei <= e2; ei++) eSet["E0" + ei] = true;
      return {
        hits: state.items.filter(function (it) { return !!eSet[it.id]; }),
        isCode: true
      };
    }

    // Layer 1A: Excel sheet code e.g. Excel表02, excel2
    m = qNs.match(/^(?:第五章)?(?:配套)?(?:电子附表)?EXCEL(?:表)?0?([1-7])$/i);
    if (m) {
      var eid = "E0" + parseInt(m[1], 10);
      if (tab === "all" || tab === "ch5_excel" || tab === "ch5") {
        return {
          hits: state.items.filter(function (it) { return it.id === eid; }),
          isCode: true
        };
      }
      return { hits: [], isCode: true };
    }

    if (/^(?:附录表|附表|表)?A5[-_.]?EXCEL$/i.test(qNs)) {
      var wIdx = state.items.filter(function (it) { return it.code_core === "A5-EXCEL"; });
      var exAll = state.items.filter(function (it) { return it.kind === "excel"; });
      return { hits: filterByTab(wIdx.concat(exAll), tab, explicitCh), isCode: true };
    }

    // Layer 1B: Ch5 sub-table code e.g. A5.6-12, 表A5.6-12, 附录表A5.6-12, a5.6.12
    m = qNs.match(/^(?:第五章)?(?:独立)?(?:附录表|附表|表|附录)?A5[.\-](\d+)[.\-](\d+)$/i);
    if (m) {
      var target5 = "A5." + parseInt(m[1], 10) + "-" + parseInt(m[2], 10);
      var hits5 = state.items.filter(function (it) {
        return it.chapter === 5 && it.code_base === target5;
      });
      return { hits: filterByTab(hits5, tab, explicitCh), isCode: true };
    }

    // Layer 1C: Ch5 top-level table or section e.g. 表A5.1, A5.2, 附录A5.3, 附录A5.10
    m = qNs.match(/^(?:第五章)?(?:独立)?(?:附录表|附表|表|附录)?A5[.\-](\d+)$/i);
    if (m) {
      var secCode5 = "A5." + parseInt(m[1], 10);
      var hits5s = [];
      if (secCode5 === "A5.3" && state.proseMap["P_CH5_A5_3"]) hits5s.push(state.proseMap["P_CH5_A5_3"]);
      if (secCode5 === "A5.9" && state.proseMap["P_CH5_A5_9"]) hits5s.push(state.proseMap["P_CH5_A5_9"]);
      state.items.forEach(function (it) {
        if (it.chapter === 5 && (it.code_base === secCode5 || it.section_code === secCode5)) {
          hits5s.push(it);
        }
      });
      if (secCode5 === "A5.9") {
        state.items.forEach(function (it) {
          if (it.code_core === "A5-EXCEL") hits5s.push(it);
        });
      }
      return {
        hits: filterByTab(hits5s, tab, tab !== "ch5_excel" ? explicitCh : null),
        isCode: true
      };
    }

    // Layer 1D: Ch6 code e.g. A6.3b, 表A6.1, 附录表A6.4, A6.4a
    m = qNs.match(/^(?:第六章)?(?:独立)?(?:附录表|附表|表|附录)?A6[.\-](\d+)([a-zA-Z])?(?:[（(]([abAB])[)）])?$/i);
    if (m) {
      var numS6 = String(parseInt(m[1], 10));
      var suf6 = (m[2] || m[3] || "").toUpperCase();
      var hits6c;
      if (suf6 && ("A6." + numS6 + suf6) === "A6.3B") {
        hits6c = state.items.filter(function (it) { return it.chapter === 6 && it.code_base === "A6.3B"; });
      } else if (suf6) {
        var tCore6 = "A6." + numS6 + suf6;
        hits6c = state.items.filter(function (it) { return it.chapter === 6 && it.code_core === tCore6; });
      } else {
        var tBase6 = "A6." + numS6;
        hits6c = state.items.filter(function (it) { return it.chapter === 6 && it.code_base === tBase6; });
      }
      return { hits: filterByTab(hits6c, tab, explicitCh), isCode: true };
    }

    // Layer 1E: Ch4 & Ch7 letter-number code e.g. A-1, D-24, D.24, 附表D-24, D-31, 附表B-1, B-1a
    m = qNs.match(/^(?:第[四七47]章)?(?:独立)?(?:附录表|附表|表|附录)?([A-Ga-g])[.\-](\d+)([a-zA-Z])?$/);
    if (m) {
      var letL = m[1].toUpperCase();
      var numL = String(parseInt(m[2], 10));
      var sufL = (m[3] || "").toUpperCase();
      var hitsL;
      if (sufL) {
        var tCoreL = letL + "-" + numL + sufL;
        hitsL = state.items.filter(function (it) {
          return (it.chapter === 4 || it.chapter === 7) && it.code_core === tCoreL;
        });
      } else {
        var tBaseL = letL + "-" + numL;
        hitsL = state.items.filter(function (it) {
          return (it.chapter === 4 || it.chapter === 7) && it.code_base === tBaseL;
        });
      }
      hitsL = filterByTab(hitsL, tab, explicitCh);
      if (preferCh7) {
        hitsL.sort(function (a, b) {
          var pa = a.chapter === 7 ? 0 : 1;
          var pb = b.chapter === 7 ? 0 : 1;
          return pa !== pb ? pa - pb : a.tbl_index - b.tbl_index;
        });
      }
      return { hits: hitsL, isCode: true };
    }

    // Layer 1F: Ch4 & Ch7 section code e.g. 附录B, 附录G, 附录D
    m = qNs.match(/^(?:第[四七47]章)?(?:独立)?附录([A-Ga-g])$/);
    if (m) {
      var secCodeL = "附录" + m[1].toUpperCase();
      var hitsSec = [];
      Object.keys(state.proseMap).forEach(function (pid) {
        var ps = state.proseMap[pid];
        if (ps.section_code === secCodeL) hitsSec.push(ps);
      });
      state.items.forEach(function (it) {
        if ((it.chapter === 4 || it.chapter === 7) && it.section_code === secCodeL) {
          hitsSec.push(it);
        }
      });
      return { hits: filterByTab(hitsSec, tab, explicitCh), isCode: true };
    }

    return { hits: [], isCode: false };
  }

  function runSmartSearch(rawQuery, tab) {
    var q = cleanQuery(rawQuery);
    if (!q) {
      return {
        items: filterByTab(state.items, tab, null),
        disambiguation: null,
        mode: "browse"
      };
    }

    var single = resolveSingleToken(q, tab);
    var hits = single.hits;
    var isCode = single.isCode;

    // Multi-part compound citation list e.g. "附录表A6.7、A6.9-A6.11及A6.13-A6.14" or "Excel表06、07"
    if (!isCode && /[、,，;；与和及]/.test(q)) {
      var parts = q.split(/[、,，;；与和及]+/).map(function (s) { return s.trim(); }).filter(Boolean);
      if (parts.length >= 2) {
        var compoundHits = [];
        var seenIds = {};
        var allOk = true;
        var lastPrefix = "";
        for (var i = 0; i < parts.length; i++) {
          var cand = parts[i];
          if (/^0[1-7]$/.test(cand) && lastPrefix === "EXCEL") cand = "Excel表" + cand;
          else if (/^\d+$/.test(cand) && lastPrefix === "A6.") cand = "A6." + cand;
          var pr = resolveSingleToken(cand, tab);
          if (!pr.isCode || pr.hits.length === 0) {
            allOk = false;
            break;
          }
          if (/excel/i.test(cand)) lastPrefix = "EXCEL";
          else if (/A6\./i.test(cand)) lastPrefix = "A6.";
          pr.hits.forEach(function (h) {
            if (!seenIds[h.id]) {
              seenIds[h.id] = true;
              compoundHits.push(h);
            }
          });
        }
        if (allOk && compoundHits.length > 0) {
          hits = compoundHits;
          isCode = true;
        }
      }
    }

    if (isCode && hits.length > 0) {
      var has4 = hits.some(function (h) { return h.chapter === 4; });
      var has7 = hits.some(function (h) { return h.chapter === 7; });
      var disambig = null;
      if (tab === "all" && has4 && has7) {
        disambig = {
          query: q,
          ch4Count: hits.filter(function (h) { return h.chapter === 4; }).length,
          ch7Count: hits.filter(function (h) { return h.chapter === 7; }).length
        };
      }
      return { items: hits, disambiguation: disambig, mode: "code_or_range" };
    }

    // Layer 4: Keyword & Full-Text Search (also matches printed page "p.151" / "p151")
    var terms = q.toLowerCase().split(/\s+/).filter(Boolean);
    var pool = filterByTab(state.items, tab, null);
    var scored = [];
    for (var j = 0; j < pool.length; j++) {
      var it = pool[j];
      var titleL = (it.title || "").toLowerCase();
      var secL = ((it.section_title || "") + " " + (it.subsection_title || "")).toLowerCase();
      var codeL = (it.display_code || "").toLowerCase();
      var kwL = (it.keywords || "").toLowerCase();
      var pgS = (it.cited_main_pages || []).map(function (p) { return "p." + p + " p" + p + " 正文" + p + "页"; }).join(" ");
      var hay = codeL + " " + titleL + " " + secL + " " + kwL + " " + pgS;

      var allMatch = true;
      for (var ti = 0; ti < terms.length; ti++) {
        if (hay.indexOf(terms[ti]) < 0) {
          allMatch = false;
          break;
        }
      }
      if (allMatch) {
        var score = 0;
        for (var tj = 0; tj < terms.length; tj++) {
          var term = terms[tj];
          if (term === codeL || term === (it.code_core || "").toLowerCase()) score += 100;
          else if (codeL.indexOf(term) >= 0) score += 50;
          if (titleL.indexOf(term) >= 0) score += 30;
          if (secL.indexOf(term) >= 0) score += 15;
          if (kwL.indexOf(term) >= 0) score += 5;
        }
        scored.push({ score: score, idx: j, item: it });
      }
    }
    scored.sort(function (a, b) {
      return b.score !== a.score ? b.score - a.score : a.idx - b.idx;
    });
    return {
      items: scored.map(function (x) { return x.item; }),
      disambiguation: null,
      mode: "keyword"
    };
  }

  /* ------------------------------------------------------------------------
     On-Demand Shard Loading & Rich Table / Excel Rendering
     ------------------------------------------------------------------------ */
  function loadShard(shardName) {
    if (state.shardCache[shardName]) {
      return Promise.resolve(state.shardCache[shardName]);
    }
    return fetch("./data/" + shardName)
      .then(function (r) {
        if (!r.ok) throw new Error("加载数据分片失败: " + shardName);
        return r.json();
      })
      .then(function (data) {
        state.shardCache[shardName] = data;
        return data;
      });
  }

  function cellHasAsteriskSig(text) {
    return /\*{1,3}/.test(text || "");
  }

  function downloadCsvBlob(filename, rows2d) {
    var lines = rows2d.map(function (row) {
      return row.map(function (val) {
        var s = String(val == null ? "" : val).replace(/\r?\n/g, " ");
        if (/[",\n]/.test(s)) {
          return '"' + s.replace(/"/g, '""') + '"';
        }
        return s;
      }).join(",");
    });
    var csvContent = "\uFEFF" + lines.join("\r\n");
    var blob = new Blob([csvContent], { type: "text/csv;charset=utf-8;" });
    var url = URL.createObjectURL(blob);
    var a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(function () { URL.revokeObjectURL(url); }, 1000);
  }

  function copyDeepLink(queryStr, tabKey) {
    var hash = "#q=" + encodeURIComponent(queryStr) + (tabKey && tabKey !== "all" ? "&ch=" + encodeURIComponent(tabKey) : "");
    var fullUrl = window.location.origin + window.location.pathname + hash;
    if (window.history && window.history.replaceState) {
      window.history.replaceState(null, "", hash);
    }
    if (navigator.clipboard && navigator.clipboard.writeText) {
      navigator.clipboard.writeText(fullUrl).then(function () {
        showToast("已复制直达链接: " + decodeURIComponent(hash));
      }).catch(function () {
        fallbackCopy(fullUrl, hash);
      });
    } else {
      fallbackCopy(fullUrl, hash);
    }
  }

  function fallbackCopy(text, hash) {
    var ta = document.createElement("textarea");
    ta.value = text;
    ta.style.position = "fixed";
    ta.style.opacity = "0";
    document.body.appendChild(ta);
    ta.select();
    try { document.execCommand("copy"); } catch (e) {}
    document.body.removeChild(ta);
    showToast("已复制直达链接: " + decodeURIComponent(hash));
  }

  function flattenWordTableToMatrix(parsedTbl) {
    var numRows = parsedTbl.rows.length;
    var numCols = parsedTbl.num_cols || 1;
    var grid = [];
    for (var r = 0; r < numRows; r++) {
      var rowArr = [];
      for (var c = 0; c < numCols; c++) rowArr.push(null);
      grid.push(rowArr);
    }
    for (var ri = 0; ri < numRows; ri++) {
      var cells = parsedTbl.rows[ri];
      var colCursor = 0;
      for (var ci = 0; ci < cells.length; ci++) {
        while (colCursor < numCols && grid[ri][colCursor] !== null) {
          colCursor++;
        }
        var cell = cells[ci];
        if (cell && typeof cell === "object" && cell.skip) {
          continue;
        }
        var txt = (cell && typeof cell === "object") ? (cell.t || "") : String(cell == null ? "" : cell);
        var cs = (cell && typeof cell === "object" && cell.cs) ? cell.cs : 1;
        var rs = (cell && typeof cell === "object" && cell.rs) ? cell.rs : 1;
        for (var dr = 0; dr < rs; dr++) {
          for (var dc = 0; dc < cs; dc++) {
            if (ri + dr < numRows && colCursor + dc < numCols) {
              grid[ri + dr][colCursor + dc] = (dr === 0 && dc === 0) ? txt : "";
            }
          }
        }
        colCursor += cs;
      }
    }
    return grid.map(function (r) {
      return r.map(function (v) { return v == null ? "" : v; });
    });
  }

  function renderWordTableHtml(item, detail) {
    var tbl = detail.table;
    var sigOnly = !!state.sigOnlyMap[item.id];
    var pdfPage = item.merged_pdf_page || item.word_pdf_page || 1;
    var pdfHref = MERGED_PDF_REL + "#page=" + pdfPage;
    var deepQuery = item.display_code;

    var html = [];
    html.push('<div class="viewer-actions">');
    html.push(
      '<button type="button" class="btn-small ' + (sigOnly ? 'active-toggle' : '') + '" data-action="toggle-sig" data-id="' + item.id + '">' +
      (sigOnly ? '&#9733; 已开启：仅高亮显著项 (* / ** / ***)' : '&#9734; 仅高亮显著项 (* / ** / ***)') +
      '</button>'
    );
    html.push(
      '<button type="button" class="btn-small" data-action="export-word-csv" data-id="' + item.id + '">&#8681; 导出此表 CSV</button>'
    );
    html.push(
      '<button type="button" class="btn-small" data-action="copy-link" data-q="' + escapeHtml(deepQuery) + '" data-tab="' + item.tab_key + '">&#128279; 复制直达链接 (#q=' + escapeHtml(deepQuery) + ')</button>'
    );
    html.push(
      '<a class="btn-small primary" href="' + escapeHtml(pdfHref) + '" target="_blank" rel="noopener">&#128196; 在带目录全集 PDF 第 ' + pdfPage + ' 页打开</a>'
    );
    html.push('</div>');

    if (detail.pre_context && detail.pre_context.length > 0) {
      html.push('<div class="pre-context-box">' + detail.pre_context.map(escapeHtml).join("<br/>") + '</div>');
    }

    var hRows = tbl.header_rows || 1;
    html.push('<div class="table-scroll-wrap">');
    html.push('<table class="academic-table' + (sigOnly ? ' sig-only-mode' : '') + '">');

    // THEAD
    html.push('<thead>');
    for (var r = 0; r < Math.min(hRows, tbl.rows.length); r++) {
      html.push('<tr>');
      var hCells = tbl.rows[r];
      var nonSkipIdx = 0;
      for (var c = 0; c < hCells.length; c++) {
        var hc = hCells[c];
        if (hc && typeof hc === "object" && hc.skip) continue;
        var hTxt = (hc && typeof hc === "object") ? hc.t : hc;
        var hCs = (hc && typeof hc === "object" && hc.cs) ? hc.cs : 1;
        var hRs = (hc && typeof hc === "object" && hc.rs) ? hc.rs : 1;
        var cls = (nonSkipIdx === 0 && hCs === 1) ? ' class="col-sticky"' : '';
        var spanAttr = (hCs > 1 ? ' colspan="' + hCs + '"' : '') + (hRs > 1 ? ' rowspan="' + hRs + '"' : '');
        html.push('<th' + cls + spanAttr + '>' + escapeHtml(hTxt) + '</th>');
        nonSkipIdx++;
      }
      html.push('</tr>');
    }
    html.push('</thead>');

    // TBODY
    html.push('<tbody>');
    for (var br = hRows; br < tbl.rows.length; br++) {
      html.push('<tr>');
      var bCells = tbl.rows[br];
      var bNonSkip = 0;
      for (var bc = 0; bc < bCells.length; bc++) {
        var cell = bCells[bc];
        if (cell && typeof cell === "object" && cell.skip) continue;
        var txt = (cell && typeof cell === "object") ? cell.t : cell;
        var cs = (cell && typeof cell === "object" && cell.cs) ? cell.cs : 1;
        var rs = (cell && typeof cell === "object" && cell.rs) ? cell.rs : 1;

        var classes = [];
        if (cs >= tbl.num_cols && tbl.num_cols > 2) {
          classes.push("section-banner-cell");
        } else if (bNonSkip === 0 && cs === 1) {
          classes.push("col-sticky");
        }
        if (cellHasAsteriskSig(txt)) {
          classes.push("is-sig-cell");
        } else {
          classes.push("non-sig-cell");
        }
        var clsAttr = classes.length ? ' class="' + classes.join(" ") + '"' : '';
        var spAttr = (cs > 1 ? ' colspan="' + cs + '"' : '') + (rs > 1 ? ' rowspan="' + rs + '"' : '');
        html.push('<td' + clsAttr + spAttr + '>' + escapeHtml(txt) + '</td>');
        bNonSkip++;
      }
      html.push('</tr>');
    }
    html.push('</tbody></table></div>');

    if (detail.notes && detail.notes.length > 0) {
      html.push('<div class="table-notes">');
      detail.notes.forEach(function (n) {
        html.push('<p>' + escapeHtml(n) + '</p>');
      });
      html.push('</div>');
    }

    return html.join("");
  }

  /* ------------------------------------------------------------------------
     Chapter-5 Excel Interactive Explorer (7,644 rows across Excel表01..07)
     ------------------------------------------------------------------------ */
  function getExcelUiState(itemId, detail) {
    if (!state.excelState[itemId]) {
      state.excelState[itemId] = {
        colFilters: {},
        keyword: "",
        sigMode: "all",
        page: 1,
        pageSize: 50,
        filteredIndices: null
      };
    }
    var st = state.excelState[itemId];
    if (!st.filteredIndices) {
      recomputeExcelFilter(st, detail);
    }
    return st;
  }

  function recomputeExcelFilter(st, detail) {
    var kw = (st.keyword || "").trim().toLowerCase();
    var kwTerms = kw ? kw.split(/\s+/).filter(Boolean) : [];
    var colPairs = [];
    Object.keys(st.colFilters).forEach(function (colIdxStr) {
      var val = st.colFilters[colIdxStr];
      if (val !== "" && val != null) {
        colPairs.push({ idx: parseInt(colIdxStr, 10), val: val });
      }
    });

    var indices = [];
    var rows = detail.rows;
    for (var i = 0; i < rows.length; i++) {
      if (st.sigMode === "sig90" && !detail.sig90[i]) continue;
      if (st.sigMode === "sig95" && !detail.sig95[i]) continue;

      var row = rows[i];
      var colOk = true;
      for (var c = 0; c < colPairs.length; c++) {
        if (row[colPairs[c].idx] !== colPairs[c].val) {
          colOk = false;
          break;
        }
      }
      if (!colOk) continue;

      if (kwTerms.length > 0) {
        var joined = row.join(" ").toLowerCase();
        var kwOk = true;
        for (var k = 0; k < kwTerms.length; k++) {
          if (joined.indexOf(kwTerms[k]) < 0) {
            kwOk = false;
            break;
          }
        }
        if (!kwOk) continue;
      }
      indices.push(i);
    }
    st.filteredIndices = indices;
    var maxPage = Math.max(1, Math.ceil(indices.length / st.pageSize));
    if (st.page > maxPage) st.page = 1;
  }

  function renderExcelExplorerHtml(item, detail) {
    var st = getExcelUiState(item.id, detail);
    var totalRows = detail.rows.length;
    var hitCount = st.filteredIndices.length;
    var totalPages = Math.max(1, Math.ceil(hitCount / st.pageSize));
    var startOffset = (st.page - 1) * st.pageSize;
    var endOffset = Math.min(hitCount, startOffset + st.pageSize);
    var pdfPage = item.merged_pdf_page || 333;
    var pdfHref = MERGED_PDF_REL + "#page=" + pdfPage;

    var html = [];
    html.push('<div class="viewer-actions">');
    html.push(
      '<button type="button" class="btn-small primary" data-action="export-excel-csv" data-id="' + item.id + '">&#8681; 导出筛选结果 CSV (' + hitCount + '行)</button>'
    );
    html.push(
      '<a class="btn-small" href="' + CH5_XLSX_REL + '" download="2019000725_卢瑞鹏_子代的夫妻关系对代际关系的影响研究_附录_第五章Excel表01至07.xlsx">&#8681; 下载原始第五章 Excel 工作簿 (.xlsx)</a>'
    );
    html.push(
      '<button type="button" class="btn-small" data-action="copy-link" data-q="' + escapeHtml(item.display_code) + '" data-tab="ch5_excel">&#128279; 复制直达链接 (#q=' + escapeHtml(item.display_code) + ')</button>'
    );
    html.push(
      '<a class="btn-small" href="' + escapeHtml(pdfHref) + '" target="_blank" rel="noopener">&#128196; 在带目录全集 PDF 第 ' + pdfPage + ' 页打开</a>'
    );
    html.push('</div>');

    // Interactive Filter Panel
    html.push('<div class="excel-filters-box" data-excel-box="' + item.id + '">');
    html.push('<div class="excel-filter-grid">');

    (detail.filter_schema || []).forEach(function (fs) {
      var curVal = st.colFilters[fs.col_index] || "";
      html.push('<div class="filter-field">');
      html.push('<label>按 ' + escapeHtml(fs.col) + ' 筛选</label>');
      html.push('<select data-excel-col-filter="' + item.id + '" data-col-idx="' + fs.col_index + '">');
      html.push('<option value="">全部 (' + fs.values.length + '类)</option>');
      fs.values.forEach(function (v) {
        var sel = (v === curVal) ? ' selected' : '';
        html.push('<option value="' + escapeHtml(v) + '"' + sel + '>' + escapeHtml(v) + '</option>');
      });
      html.push('</select></div>');
    });

    // Significance filter
    html.push('<div class="filter-field">');
    html.push('<label>显著性 / 区间判据筛选</label>');
    html.push('<select data-excel-sig-filter="' + item.id + '">');
    html.push('<option value="all"' + (st.sigMode === "all" ? ' selected' : '') + '>全部记录 (' + totalRows + '行)</option>');
    html.push('<option value="sig90"' + (st.sigMode === "sig90" ? ' selected' : '') + '>' + escapeHtml(detail.sig_label) + ' (' + detail.sig90_count + '行)</option>');
    if (detail.sig95_count > 0 && detail.sig95_count !== detail.sig90_count) {
      html.push('<option value="sig95"' + (st.sigMode === "sig95" ? ' selected' : '') + '>严格显著 p&lt;0.05 / 95%排除零 (' + detail.sig95_count + '行)</option>');
    }
    html.push('</select></div>');

    // In-sheet keyword filter
    html.push('<div class="filter-field">');
    html.push('<label>表内关键词检索</label>');
    html.push(
      '<input type="search" data-excel-kw-filter="' + item.id + '" value="' + escapeHtml(st.keyword) + '" placeholder="搜模型号、变量名、路径..." />'
    );
    html.push('</div>');

    html.push('</div>'); // end grid

    html.push('<div class="excel-status-bar">');
    html.push(
      '<span>当前筛选命中：<strong>' + hitCount + '</strong> / ' + totalRows + ' 行' +
      (hitCount > 0 ? '（当前显示第 ' + (startOffset + 1) + '–' + endOffset + ' 行，每页 50 行）' : '') +
      '</span>'
    );
    html.push(
      '<button type="button" class="btn-small" data-action="reset-excel-filters" data-id="' + item.id + '">重置全部筛选条件</button>'
    );
    html.push('</div></div>');

    // Data Grid
    html.push('<div class="table-scroll-wrap">');
    html.push('<table class="academic-table"><thead><tr>');
    html.push('<th class="col-sticky">#行号</th>');
    detail.columns.forEach(function (colName) {
      html.push('<th>' + escapeHtml(colName) + '</th>');
    });
    html.push('</tr></thead><tbody>');

    if (hitCount === 0) {
      html.push('<tr><td colspan="' + (detail.columns.length + 1) + '" style="padding:18px;color:#767676;">当前筛选条件下无匹配行，请放宽或重置筛选条件。</td></tr>');
    } else {
      for (var p = startOffset; p < endOffset; p++) {
        var rowIdx = st.filteredIndices[p];
        var rowData = detail.rows[rowIdx];
        var isRowSig = !!detail.sig90[rowIdx];
        html.push('<tr>');
        html.push('<td class="col-sticky' + (isRowSig ? ' sig-cell-badge' : '') + '">' + (rowIdx + 1) + (isRowSig ? ' ★' : '') + '</td>');
        for (var ci = 0; ci < detail.columns.length; ci++) {
          var cv = rowData[ci] || "";
          var cCls = cellHasAsteriskSig(cv) ? ' class="sig-cell-badge"' : '';
          html.push('<td' + cCls + '>' + escapeHtml(cv) + '</td>');
        }
        html.push('</tr>');
      }
    }
    html.push('</tbody></table></div>');

    // 50-row Fast Pagination
    if (totalPages > 1) {
      html.push('<div class="pagination-bar">');
      html.push('<button type="button" class="btn-small" data-action="excel-page" data-id="' + item.id + '" data-page="1"' + (st.page <= 1 ? ' disabled' : '') + '>首页</button>');
      html.push('<button type="button" class="btn-small" data-action="excel-page" data-id="' + item.id + '" data-page="' + (st.page - 1) + '"' + (st.page <= 1 ? ' disabled' : '') + '>&larr; 上一页 (50行)</button>');
      html.push('<span>第 <strong>' + st.page + '</strong> / ' + totalPages + ' 页</span>');
      html.push('<button type="button" class="btn-small" data-action="excel-page" data-id="' + item.id + '" data-page="' + (st.page + 1) + '"' + (st.page >= totalPages ? ' disabled' : '') + '>下一页 (50行) &rarr;</button>');
      html.push('<button type="button" class="btn-small" data-action="excel-page" data-id="' + item.id + '" data-page="' + totalPages + '"' + (st.page >= totalPages ? ' disabled' : '') + '>末页</button>');
      html.push('</div>');
    }

    return html.join("");
  }

  function renderProseCardHtml(item) {
    var pdfPage = item.merged_pdf_page || item.word_pdf_page || 1;
    var pdfHref = MERGED_PDF_REL + "#page=" + pdfPage;
    var html = [];
    html.push('<div class="viewer-actions">');
    html.push(
      '<button type="button" class="btn-small" data-action="copy-link" data-q="' + escapeHtml(item.section_code) + '" data-tab="' + item.tab_key + '">&#128279; 复制直达链接 (#q=' + escapeHtml(item.section_code) + ')</button>'
    );
    html.push(
      '<a class="btn-small primary" href="' + escapeHtml(pdfHref) + '" target="_blank" rel="noopener">&#128196; 在带目录全集 PDF 第 ' + pdfPage + ' 页打开</a>'
    );
    html.push('</div>');
    html.push('<div class="prose-content">');
    (item.paragraphs || []).forEach(function (p) {
      html.push('<p>' + escapeHtml(p) + '</p>');
    });
    html.push('</div>');
    return html.join("");
  }

  /* ------------------------------------------------------------------------
     Card Expansion & Results List Rendering
     ------------------------------------------------------------------------ */
  function populateCardBody(itemId) {
    var bodyEl = document.getElementById("card-body-" + itemId);
    if (!bodyEl) return;
    var item = state.itemById[itemId];
    if (!item) return;

    if (item.kind === "prose") {
      bodyEl.innerHTML = renderProseCardHtml(item);
      return;
    }

    bodyEl.innerHTML = '<div style="padding:14px;color:#767676;font-size:13.5px;">正在加载结构化附表数据...</div>';
    loadShard(item.shard)
      .then(function (shardData) {
        if (item.kind === "word") {
          var detail = shardData[item.id];
          if (!detail) {
            bodyEl.innerHTML = '<div style="color:#A5222D;">未找到表数据: ' + escapeHtml(item.id) + '</div>';
            return;
          }
          bodyEl.innerHTML = renderWordTableHtml(item, detail);
        } else if (item.kind === "excel") {
          bodyEl.innerHTML = renderExcelExplorerHtml(item, shardData);
        }
      })
      .catch(function (err) {
        bodyEl.innerHTML = '<div style="color:#A5222D;">加载失败: ' + escapeHtml(err.message) + '</div>';
      });
  }

  function renderDisambiguationBanner() {
    var box = document.getElementById("disambigContainer");
    if (!box) return;
    var dis = state.disambiguation;
    if (!dis) {
      box.innerHTML = "";
      return;
    }
    box.innerHTML =
      '<div class="disambig-banner" role="region" aria-label="跨章同名编号消歧提示">' +
        '<div class="disambig-title">&#9888; 跨章同名附表编号消歧提示：「' + escapeHtml(dis.query) + '」在第四章与第七章同时存在</div>' +
        '<div class="disambig-desc">' +
          '第四章独立附录（夫妻利益共同体，表A-1至表F-144）与第七章独立附录（代际关系类型潜转变，附表A-1至附表F-2）均采用字母分节编号。' +
          '已在下方<strong>同时置顶列出第四章（' + dis.ch4Count + ' 项）与第七章（' + dis.ch7Count + ' 项）全部对应结果</strong>，您也可一键锁定单章：' +
        '</div>' +
        '<div class="disambig-actions">' +
          '<button type="button" class="btn-small primary" data-action="lock-tab" data-tab="ch4">仅看【第四章·夫妻利益共同体】(' + dis.ch4Count + '项)</button>' +
          '<button type="button" class="btn-small primary" data-action="lock-tab" data-tab="ch7">仅看【第七章·代际关系类型潜转变】(' + dis.ch7Count + '项)</button>' +
        '</div>' +
      '</div>';
  }

  function renderResultsList() {
    renderDisambiguationBanner();

    var summaryEl = document.getElementById("resultsSummaryText");
    var batchEl = document.getElementById("resultsBatchActions");
    var listEl = document.getElementById("resultsList");
    var pagEl = document.getElementById("listPagination");

    var total = state.currentResults.length;
    var totalPages = Math.max(1, Math.ceil(total / state.listPageSize));
    if (state.listPage > totalPages) state.listPage = 1;

    var start = (state.listPage - 1) * state.listPageSize;
    var end = Math.min(total, start + state.listPageSize);
    var pageItems = state.currentResults.slice(start, end);

    var modeLabel = state.searchMode === "code_or_range"
      ? "精确编号 / 区间展开命中"
      : (state.searchMode === "keyword" ? "全文关键词命中" : "当前目录浏览");
    summaryEl.innerHTML =
      modeLabel + "：共 <strong>" + total + "</strong> 项" +
      (total > state.listPageSize ? "（当前第 " + (start + 1) + "–" + end + " 项）" : "");

    if (total > 1 && total <= 12) {
      batchEl.innerHTML =
        '<button type="button" class="btn-small" data-action="expand-all-visible">一键展开当前全部 ' + total + ' 项</button>' +
        '<button type="button" class="btn-small" data-action="collapse-all-visible">全部收起</button>';
    } else {
      batchEl.innerHTML = "";
    }

    if (total === 0) {
      listEl.innerHTML =
        '<div class="card" style="text-align:center;padding:28px 16px;color:#525252;">' +
          '<p style="margin:0 0 8px;font-size:16px;font-weight:700;">未找到匹配的附表记录</p>' +
          '<p style="margin:0 0 12px;font-size:13.5px;color:#767676;">若您锁定了特定章节标签，可尝试切回「全部(538)」或使用上方快捷示例词。</p>' +
          '<button type="button" class="btn-small primary" data-action="reset-all-search">恢复显示全部 538 表</button>' +
        '</div>';
      pagEl.innerHTML = "";
      return;
    }

    var cardsHtml = pageItems.map(function (it) {
      var isExp = !!state.expandedIds[it.id];
      var pdfPage = it.merged_pdf_page || it.word_pdf_page || 1;
      var tagCls = it.kind === "excel" ? "ch-tag excel-tag" : "ch-tag";
      var dimText = it.kind === "excel"
        ? (it.rows_count + " 行 × " + it.cols_count + " 列 · 交互筛选")
        : (it.kind === "prose" ? "方法与边界说明全文" : (it.rows_count + " 行 × " + it.cols_count + " 列"));
      var citedHtml = (it.cited_main_pages && it.cited_main_pages.length > 0)
        ? '<span class="cited-tag">正文 p.' + it.cited_main_pages.join(", p.") + ' 引用</span>'
        : '';

      return (
        '<article class="item-card' + (isExp ? ' expanded' : '') + '" id="card-' + it.id + '">' +
          '<div class="item-card-header" data-action="toggle-card" data-id="' + it.id + '">' +
            '<div class="item-header-main">' +
              '<div class="item-badges">' +
                '<span class="' + tagCls + '">【' + escapeHtml(it.chapter_badge) + '】</span>' +
                '<span class="meta-tag">' + escapeHtml(dimText) + '</span>' +
                '<span class="meta-tag">全集 PDF p.' + pdfPage + '</span>' +
                citedHtml +
              '</div>' +
              '<h3 class="item-title">' + escapeHtml(it.title) + '</h3>' +
              (it.section_title ? '<div class="item-sec-sub">所属分节：' + escapeHtml(it.section_title) + (it.subsection_title ? ' ／ ' + escapeHtml(it.subsection_title) : '') + '</div>' : '') +
            '</div>' +
            '<div class="item-expand-indicator">' + (isExp ? '收起表格 &#9652;' : '查看全表 &#9662;') + '</div>' +
          '</div>' +
          '<div class="item-card-body" id="card-body-' + it.id + '" style="display:' + (isExp ? 'block' : 'none') + ';"></div>' +
        '</article>'
      );
    }).join("");

    listEl.innerHTML = cardsHtml;

    // Hydrate expanded cards
    pageItems.forEach(function (it) {
      if (state.expandedIds[it.id]) {
        populateCardBody(it.id);
      }
    });

    if (totalPages > 1) {
      pagEl.innerHTML =
        '<button type="button" class="btn-small" data-action="list-page" data-page="' + (state.listPage - 1) + '"' + (state.listPage <= 1 ? ' disabled' : '') + '>&larr; 上一页</button>' +
        '<span>第 <strong>' + state.listPage + '</strong> / ' + totalPages + ' 页（共 ' + total + ' 项）</span>' +
        '<button type="button" class="btn-small" data-action="list-page" data-page="' + (state.listPage + 1) + '"' + (state.listPage >= totalPages ? ' disabled' : '') + '>下一页 &rarr;</button>';
    } else {
      pagEl.innerHTML = "";
    }
  }

  function executeQueryAndRender(opts) {
    opts = opts || {};
    var res = runSmartSearch(state.query, state.activeTab);
    state.currentResults = res.items;
    state.disambiguation = res.disambiguation;
    state.searchMode = res.mode;
    state.listPage = 1;
    state.expandedIds = {};

    // Auto-expand top match(es) when user performs an explicit code/range query or single hit!
    if (state.query.trim() !== "") {
      if (res.items.length >= 1 && res.items.length <= 2) {
        res.items.forEach(function (it) { state.expandedIds[it.id] = true; });
      } else if (res.mode === "code_or_range" && res.items.length > 2) {
        state.expandedIds[res.items[0].id] = true;
      } else if (res.items.length === 1) {
        state.expandedIds[res.items[0].id] = true;
      }
    }

    // Update UI controls state
    var inputEl = document.getElementById("searchInput");
    if (inputEl && inputEl.value !== state.query) inputEl.value = state.query;
    var clearBtn = document.getElementById("clearSearchBtn");
    if (clearBtn) clearBtn.classList.toggle("visible", state.query.length > 0);

    document.querySelectorAll(".chapter-pill").forEach(function (btn) {
      btn.classList.toggle("active", btn.getAttribute("data-tab") === state.activeTab);
    });
    document.querySelectorAll(".example-chip").forEach(function (chip) {
      chip.classList.toggle("active", chip.getAttribute("data-query") === state.query);
    });

    if (!opts.skipHashSync) {
      var hashParts = [];
      if (state.query) hashParts.push("q=" + encodeURIComponent(state.query));
      if (state.activeTab && state.activeTab !== "all") hashParts.push("ch=" + encodeURIComponent(state.activeTab));
      var newHash = hashParts.length ? ("#" + hashParts.join("&")) : (window.location.pathname + window.location.search);
      if (window.history && window.history.replaceState) {
        window.history.replaceState(null, "", newHash);
      }
    }

    renderResultsList();
  }

  /* ------------------------------------------------------------------------
     Reverse Printed-Dissertation Navigation (192 Citations)
     ------------------------------------------------------------------------ */
  function highlightCitationToken(snippet, rawMatch) {
    var safeSnip = escapeHtml(snippet);
    var safeTok = escapeHtml(rawMatch);
    if (!safeTok) return safeSnip;
    return safeSnip.split(safeTok).join("<mark>" + safeTok + "</mark>");
  }

  function renderReverseCitations() {
    var box = document.getElementById("citationsListContainer");
    if (!box) return;
    if (!state.citations || state.citations.length === 0) {
      box.innerHTML = '<div style="padding:14px;color:#767676;">暂无引用数据</div>';
      return;
    }

    var chFilter = state.revChapter;
    var kw = (state.revFilter || "").trim().toLowerCase().replace(/^p\.?/i, "");

    var filtered = state.citations.filter(function (c) {
      if (chFilter !== "all" && String(c.chapter) !== String(chFilter)) return false;
      if (!kw) return true;
      var hay = (
        c.arabic_page + " p." + c.arabic_page + " " +
        c.section + " " +
        c.source_label + " " +
        c.token + " " +
        c.raw_match + " " +
        c.context_snippet
      ).toLowerCase();
      return hay.indexOf(kw) >= 0;
    });

    if (filtered.length === 0) {
      box.innerHTML = '<div style="padding:14px;color:#767676;font-size:13px;">未找到符合该页码或关键词的正文引用记录。</div>';
      return;
    }

    box.innerHTML = filtered.map(function (c) {
      return (
        '<div class="citation-row" data-action="jump-citation" data-cit-idx="' + c.citation_index + '">' +
          '<div class="citation-meta">' +
            '<span class="page-pill">正文 p.' + c.arabic_page + '</span>' +
            '<span class="sec-pill">' + escapeHtml(c.chapter_label + " · " + (c.section || "章节正文")) + '</span>' +
            '<span class="src-pill">' + escapeHtml(c.source_label) + '</span>' +
            '<span class="target-pill">直达：' + escapeHtml(c.token) + (c.target_count > 1 ? ' (' + c.target_count + '表)' : '') + ' &rarr;</span>' +
          '</div>' +
          '<div class="citation-snippet">' + highlightCitationToken(c.context_snippet, c.raw_match) + '</div>' +
        '</div>'
      );
    }).join("");
  }

  function updateReverseChapterCounts() {
    var counts = { all: state.citations.length, 4: 0, 5: 0, 6: 0, 7: 0 };
    state.citations.forEach(function (c) {
      counts[c.chapter] = (counts[c.chapter] || 0) + 1;
    });
    document.querySelectorAll("[data-rev-ch]").forEach(function (btn) {
      var k = btn.getAttribute("data-rev-ch");
      if (k === "all") btn.textContent = "全部章节 (" + counts.all + ")";
      else if (k === "4") btn.textContent = "第四章 (" + counts[4] + ")";
      else if (k === "5") btn.textContent = "第五章 (" + counts[5] + ")";
      else if (k === "6") btn.textContent = "第六章 (" + counts[6] + ")";
      else if (k === "7") btn.textContent = "第七章 (" + counts[7] + ")";
    });
  }

  /* ------------------------------------------------------------------------
     Event Delegation & Hash Initialization
     ------------------------------------------------------------------------ */
  function readUrlHash() {
    var h = (window.location.hash || "").replace(/^#/, "");
    if (!h) return;
    var params = {};
    h.split("&").forEach(function (pair) {
      var eq = pair.indexOf("=");
      if (eq > 0) {
        params[decodeURIComponent(pair.slice(0, eq))] = decodeURIComponent(pair.slice(eq + 1));
      }
    });
    if (params.q != null) state.query = params.q;
    if (params.ch && /^(all|ch4|ch5|ch5_excel|ch6|ch7)$/.test(params.ch)) {
      state.activeTab = params.ch;
    }
  }

  function bindEvents() {
    var form = document.getElementById("searchForm");
    var input = document.getElementById("searchInput");
    var clearBtn = document.getElementById("clearSearchBtn");

    form.addEventListener("submit", function (e) {
      e.preventDefault();
      state.query = input.value;
      executeQueryAndRender();
    });

    var debounceTimer = null;
    input.addEventListener("input", function () {
      clearBtn.classList.toggle("visible", input.value.length > 0);
      clearTimeout(debounceTimer);
      debounceTimer = setTimeout(function () {
        state.query = input.value;
        executeQueryAndRender();
      }, 110);
    });

    clearBtn.addEventListener("click", function () {
      state.query = "";
      input.value = "";
      input.focus();
      executeQueryAndRender();
    });

    // Quick-example chips
    document.getElementById("exampleChipsBar").addEventListener("click", function (e) {
      var btn = e.target.closest(".example-chip");
      if (!btn) return;
      var q = btn.getAttribute("data-query") || "";
      state.query = q;
      // Reset tab to 'all' so cross-chapter disambiguation & cross-chapter demos always work on 1 tap
      state.activeTab = "all";
      executeQueryAndRender();
    });

    // Chapter filter pills
    document.getElementById("chapterPillsBar").addEventListener("click", function (e) {
      var btn = e.target.closest(".chapter-pill");
      if (!btn) return;
      state.activeTab = btn.getAttribute("data-tab") || "all";
      executeQueryAndRender();
    });

    // Reverse Printed-Dissertation Navigation toggle & filters
    document.getElementById("reverseNavToggle").addEventListener("click", function () {
      state.revOpen = !state.revOpen;
      var body = document.getElementById("reverseNavBody");
      var chev = document.getElementById("reverseNavChevron");
      this.setAttribute("aria-expanded", state.revOpen ? "true" : "false");
      body.classList.toggle("open", state.revOpen);
      chev.innerHTML = state.revOpen ? "收起反查目录 &#9652;" : "展开反查目录 &#9662;";
    });

    document.getElementById("reverseChTabs").addEventListener("click", function (e) {
      var btn = e.target.closest("[data-rev-ch]");
      if (!btn) return;
      state.revChapter = btn.getAttribute("data-rev-ch") || "all";
      document.querySelectorAll("[data-rev-ch]").forEach(function (b) {
        b.classList.toggle("active", b === btn);
      });
      renderReverseCitations();
    });

    document.getElementById("reverseFilterInput").addEventListener("input", function () {
      state.revFilter = this.value;
      renderReverseCitations();
    });

    // Global delegated clicks for cards, viewer buttons, pagination, citations
    document.body.addEventListener("click", function (e) {
      var actEl = e.target.closest("[data-action]");
      if (!actEl) return;
      var action = actEl.getAttribute("data-action");

      if (action === "toggle-card") {
        var id = actEl.getAttribute("data-id");
        var nowExp = !state.expandedIds[id];
        state.expandedIds[id] = nowExp;
        var cardEl = document.getElementById("card-" + id);
        var bodyEl = document.getElementById("card-body-" + id);
        if (cardEl && bodyEl) {
          cardEl.classList.toggle("expanded", nowExp);
          bodyEl.style.display = nowExp ? "block" : "none";
          var ind = cardEl.querySelector(".item-expand-indicator");
          if (ind) ind.innerHTML = nowExp ? "收起表格 &#9652;" : "查看全表 &#9662;";
          if (nowExp) populateCardBody(id);
        }
      } else if (action === "toggle-sig") {
        var sid = actEl.getAttribute("data-id");
        state.sigOnlyMap[sid] = !state.sigOnlyMap[sid];
        populateCardBody(sid);
      } else if (action === "export-word-csv") {
        var wid = actEl.getAttribute("data-id");
        var wItem = state.itemById[wid];
        if (wItem && state.shardCache[wItem.shard] && state.shardCache[wItem.shard][wid]) {
          var detail = state.shardCache[wItem.shard][wid];
          var matrix = flattenWordTableToMatrix(detail.table);
          downloadCsvBlob(wItem.display_code + "_" + wItem.id + ".csv", matrix);
          showToast("已导出 CSV：" + wItem.display_code);
        }
      } else if (action === "export-excel-csv") {
        var eid = actEl.getAttribute("data-id");
        var eItem = state.itemById[eid];
        var eDetail = eItem ? state.shardCache[eItem.shard] : null;
        if (eItem && eDetail) {
          var st = getExcelUiState(eid, eDetail);
          var outRows = [eDetail.columns].concat(
            st.filteredIndices.map(function (ri) { return eDetail.rows[ri]; })
          );
          downloadCsvBlob(eItem.display_code + "_筛选结果_" + st.filteredIndices.length + "行.csv", outRows);
          showToast("已导出筛选结果 CSV（" + st.filteredIndices.length + " 行）");
        }
      } else if (action === "reset-excel-filters") {
        var rid = actEl.getAttribute("data-id");
        var rItem = state.itemById[rid];
        var rDetail = rItem ? state.shardCache[rItem.shard] : null;
        if (rItem && rDetail) {
          state.excelState[rid] = { colFilters: {}, keyword: "", sigMode: "all", page: 1, pageSize: 50, filteredIndices: null };
          populateCardBody(rid);
        }
      } else if (action === "excel-page") {
        var pid = actEl.getAttribute("data-id");
        var pNum = parseInt(actEl.getAttribute("data-page"), 10);
        var pItem = state.itemById[pid];
        var pDetail = pItem ? state.shardCache[pItem.shard] : null;
        if (pItem && pDetail && state.excelState[pid]) {
          var maxP = Math.max(1, Math.ceil(state.excelState[pid].filteredIndices.length / state.excelState[pid].pageSize));
          if (pNum >= 1 && pNum <= maxP) {
            state.excelState[pid].page = pNum;
            populateCardBody(pid);
          }
        }
      } else if (action === "copy-link") {
        copyDeepLink(actEl.getAttribute("data-q") || "", actEl.getAttribute("data-tab") || "all");
      } else if (action === "lock-tab") {
        state.activeTab = actEl.getAttribute("data-tab") || "all";
        executeQueryAndRender();
      } else if (action === "reset-all-search") {
        state.query = "";
        state.activeTab = "all";
        executeQueryAndRender();
      } else if (action === "expand-all-visible") {
        state.currentResults.forEach(function (it) { state.expandedIds[it.id] = true; });
        renderResultsList();
      } else if (action === "collapse-all-visible") {
        state.expandedIds = {};
        renderResultsList();
      } else if (action === "list-page") {
        var lp = parseInt(actEl.getAttribute("data-page"), 10);
        var maxLp = Math.max(1, Math.ceil(state.currentResults.length / state.listPageSize));
        if (lp >= 1 && lp <= maxLp) {
          state.listPage = lp;
          renderResultsList();
          var rt = document.getElementById("resultsToolbar");
          if (rt) rt.scrollIntoView({ behavior: "smooth", block: "start" });
        }
      } else if (action === "jump-citation") {
        var cIdx = parseInt(actEl.getAttribute("data-cit-idx"), 10);
        var cit = state.citations.find(function (x) { return x.citation_index === cIdx; });
        if (cit) {
          state.query = cit.query_str;
          state.activeTab = cit.query_tab || "all";
          executeQueryAndRender();
          var targetEl = document.getElementById("resultsToolbar");
          if (targetEl) targetEl.scrollIntoView({ behavior: "smooth", block: "start" });
          showToast("已定位正文 p." + cit.arabic_page + " 引用：" + cit.token);
        }
      }
    });

    // Delegated change & input listeners for Excel interactive dropdowns & search
    document.body.addEventListener("change", function (e) {
      var colSel = e.target.closest("[data-excel-col-filter]");
      if (colSel) {
        var eid = colSel.getAttribute("data-excel-col-filter");
        var colIdx = colSel.getAttribute("data-col-idx");
        var item = state.itemById[eid];
        var detail = item ? state.shardCache[item.shard] : null;
        if (item && detail) {
          var st = getExcelUiState(eid, detail);
          st.colFilters[colIdx] = colSel.value;
          st.page = 1;
          recomputeExcelFilter(st, detail);
          populateCardBody(eid);
        }
        return;
      }
      var sigSel = e.target.closest("[data-excel-sig-filter]");
      if (sigSel) {
        var sid = sigSel.getAttribute("data-excel-sig-filter");
        var sItem = state.itemById[sid];
        var sDetail = sItem ? state.shardCache[sItem.shard] : null;
        if (sItem && sDetail) {
          var sst = getExcelUiState(sid, sDetail);
          sst.sigMode = sigSel.value;
          sst.page = 1;
          recomputeExcelFilter(sst, sDetail);
          populateCardBody(sid);
        }
      }
    });

    var excelKwTimer = null;
    document.body.addEventListener("input", function (e) {
      var kwInp = e.target.closest("[data-excel-kw-filter]");
      if (!kwInp) return;
      var eid = kwInp.getAttribute("data-excel-kw-filter");
      var val = kwInp.value;
      var cursorPos = kwInp.selectionStart;
      clearTimeout(excelKwTimer);
      excelKwTimer = setTimeout(function () {
        var item = state.itemById[eid];
        var detail = item ? state.shardCache[item.shard] : null;
        if (item && detail) {
          var st = getExcelUiState(eid, detail);
          st.keyword = val;
          st.page = 1;
          recomputeExcelFilter(st, detail);
          populateCardBody(eid);
          var newInp = document.querySelector('[data-excel-kw-filter="' + eid + '"]');
          if (newInp) {
            newInp.focus();
            try { newInp.setSelectionRange(cursorPos, cursorPos); } catch (err) {}
          }
        }
      }, 160);
    });

    window.addEventListener("hashchange", function () {
      readUrlHash();
      executeQueryAndRender({ skipHashSync: true });
    });
  }

  /* ------------------------------------------------------------------------
     Boot Sequence (<0.4s Instant Boot via Lightweight catalog_538.json)
     ------------------------------------------------------------------------ */
  function init() {
    readUrlHash();
    bindEvents();

    fetch("./data/catalog_538.json")
      .then(function (r) {
        if (!r.ok) throw new Error("HTTP " + r.status);
        return r.json();
      })
      .then(function (cat) {
        state.catalog = cat;
        state.items = cat.items || [];
        state.proseMap = cat.prose_sections || {};
        state.items.forEach(function (it) { state.itemById[it.id] = it; });
        Object.keys(state.proseMap).forEach(function (pid) {
          state.itemById[pid] = state.proseMap[pid];
        });
        executeQueryAndRender({ skipHashSync: true });
      })
      .catch(function (err) {
        var listEl = document.getElementById("resultsList");
        if (listEl) {
          listEl.innerHTML = '<div class="card" style="color:#A5222D;">加载主目录索引失败：' + escapeHtml(err.message) + '</div>';
        }
      });

    fetch("./data/main_citations_192.json")
      .then(function (r) { return r.ok ? r.json() : null; })
      .then(function (data) {
        if (!data || !data.citations) return;
        state.citations = data.citations;
        updateReverseChapterCounts();
        renderReverseCitations();
      })
      .catch(function () {});
  }

  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", init);
  } else {
    init();
  }
})();
