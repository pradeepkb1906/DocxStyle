/**
 * DocxEngine v1.0.0
 * CDN-ready library for rendering DOC_DATA into preview + DOCX download.
 *
 * Usage: Define window.DOC_DATA in a <script> block, then load this file.
 *
 * CDN: https://cdn.jsdelivr.net/gh/pradeepkb1906/DocxStyle@main/docx-engine.js
 *
 * Dependencies (load BEFORE this script):
 *   - Chart.js 4.x
 *   - chartjs-plugin-datalabels 2.x
 *   - @gc123/html-docx-js
 *   - FileSaver.js 2.x
 */
(function () {
  "use strict";

  // ==========================================================================
  // BUILT-IN STYLE PRESETS
  // ==========================================================================
  var STYLES = {
    carbon: {
      id: "carbon", name: "IBM Carbon",
      bg: "#ffffff", text: "#161616", primary: "#0f62fe", accent: "#393939",
      border: "#e0e0e0", subtle: "#f4f4f4", secondary: "#525252",
      success: "#24a148", warning: "#f1c21b", purple: "#8a3ffc",
      font: "'IBM Plex Sans', Calibri, sans-serif",
      chartColors: ["#0f62fe","#6929c4","#1192e8","#005d5d","#9f1853","#fa4d56","#570408","#198038"]
    },
    material: {
      id: "material", name: "Material Design",
      bg: "#ffffff", text: "#212121", primary: "#1976D2", accent: "#FF5722",
      border: "#e0e0e0", subtle: "#FAFAFA", secondary: "#757575",
      success: "#388E3C", warning: "#F57C00", purple: "#7B1FA2",
      font: "'Roboto', sans-serif",
      chartColors: ["#1976D2","#388E3C","#F57C00","#7B1FA2","#0097A7","#C2185B","#5D4037","#455A64"]
    },
    fluent: {
      id: "fluent", name: "Microsoft Fluent",
      bg: "#ffffff", text: "#242424", primary: "#0078D4", accent: "#005A9E",
      border: "#EDEBE9", subtle: "#F3F2F1", secondary: "#605E5C",
      success: "#00AD56", warning: "#FFC83D", purple: "#8764B8",
      font: "'Segoe UI', sans-serif",
      chartColors: ["#0078D4","#2B88D8","#00B294","#E74856","#FFC83D","#8764B8","#00AD56","#D83B01"]
    },
    apple: {
      id: "apple", name: "Apple Human Interface",
      bg: "#ffffff", text: "#1D1D1F", primary: "#007AFF", accent: "#34C759",
      border: "#D2D2D7", subtle: "#F5F5F7", secondary: "#86868B",
      success: "#34C759", warning: "#FF9500", purple: "#AF52DE",
      font: "-apple-system, 'Helvetica Neue', sans-serif",
      chartColors: ["#007AFF","#34C759","#FF9500","#FF2D55","#AF52DE","#5856D6","#FF3B30","#5AC8FA"]
    },
    corporate: {
      id: "corporate", name: "Classic Corporate",
      bg: "#ffffff", text: "#333333", primary: "#003366", accent: "#B8860B",
      border: "#cccccc", subtle: "#f5f5f5", secondary: "#666666",
      success: "#006400", warning: "#B8860B", purple: "#4B0082",
      font: "'Times New Roman', serif",
      chartColors: ["#003366","#B8860B","#8B0000","#006400","#4B0082","#2F4F4F","#CD853F","#708090"]
    },
    minimal: {
      id: "minimal", name: "Minimal Clean",
      bg: "#ffffff", text: "#2d2d2d", primary: "#111111", accent: "#0066ff",
      border: "#eaeaea", subtle: "#fafafa", secondary: "#888888",
      success: "#16a34a", warning: "#d97706", purple: "#7c3aed",
      font: "'Inter', Helvetica, sans-serif",
      chartColors: ["#111111","#0066ff","#888888","#333333","#666666","#aaaaaa","#0044cc","#444444"]
    },
    academic: {
      id: "academic", name: "Academic Formal",
      bg: "#fffdf8", text: "#1a1a1a", primary: "#8b0000", accent: "#8b6914",
      border: "#d4c5a0", subtle: "#f5f0e8", secondary: "#555555",
      success: "#2d6a2d", warning: "#cc8400", purple: "#6a2d6a",
      font: "'Georgia', serif",
      chartColors: ["#8b0000","#8b6914","#2d6a2d","#6a2d6a","#4a6741","#a0522d","#483d8b","#8b4513"]
    }
  };

  // ==========================================================================
  // STYLE RESOLVER -- merges DOC_DATA.style with preset defaults
  // ==========================================================================
  function resolveStyle(docData) {
    var S = docData.style || {};
    if (S.id && STYLES[S.id]) {
      var preset = STYLES[S.id];
      for (var key in preset) {
        if (preset.hasOwnProperty(key) && S[key] === undefined) {
          S[key] = preset[key];
        }
      }
    }
    var def = STYLES.carbon;
    for (var k in def) {
      if (def.hasOwnProperty(k) && S[k] === undefined) {
        S[k] = def[k];
      }
    }
    docData.style = S;
    return S;
  }

  // ==========================================================================
  // PREVIEW SHELL POPULATION
  // ==========================================================================
  function setText(id, val) {
    var el = document.getElementById(id);
    if (el) el.textContent = val || "";
  }
  function setHTML(id, val) {
    var el = document.getElementById(id);
    if (el) el.innerHTML = val || "";
  }

  function populatePreview(D, S) {
    setText("docTitle", D.meta.title);
    setText("docSubtitle", D.meta.subtitle);
    document.title = D.meta.title;

    var metaHtml = "<span>Date: " + D.meta.date + "</span>"
      + "<span>Audience: " + D.meta.audience + "</span>"
      + "<span>Type: " + D.meta.docType + "</span>"
      + "<span>Style: " + D.meta.style + "</span>"
      + "<span>Classification: " + (D.meta.classification || "Confidential") + "</span>";
    setHTML("docMeta", metaHtml);

    // TOC
    var tocEl = document.getElementById("tocList");
    if (tocEl) {
      D.sections.forEach(function (sec) {
        var a = document.createElement("a");
        a.href = "#" + sec.id;
        a.textContent = sec.title;
        tocEl.appendChild(a);
      });
    }

    // KPIs
    if (D.kpis && D.kpis.length) {
      var kpiCard = document.getElementById("kpiCard");
      if (kpiCard) kpiCard.style.display = "block";
      var row = document.getElementById("kpiRow");
      if (row) {
        D.kpis.forEach(function (k) {
          var div = document.createElement("div");
          div.className = "kpi";
          if (k.color) div.style.borderLeftColor = k.color;
          div.innerHTML = '<div class="kpi-val"' + (k.color ? ' style="color:' + k.color + '"' : "") + ">"
            + k.value + '</div><div class="kpi-lbl">' + k.label + "</div>";
          row.appendChild(div);
        });
      }
    }

    // Section previews
    var secEl = document.getElementById("sectionsList");
    if (secEl) {
      D.sections.forEach(function (sec) {
        var div = document.createElement("div");
        div.className = "section-preview";
        var firstP = "";
        for (var i = 0; i < sec.content.length; i++) {
          if (sec.content[i].type === "p") { firstP = sec.content[i].text; break; }
        }
        if (firstP.length > 200) firstP = firstP.substring(0, 200) + "...";
        div.innerHTML = "<h3>" + sec.title + "</h3><p>" + firstP + "</p>";
        secEl.appendChild(div);
      });
    }
  }

  // ==========================================================================
  // BUILD FULL HTML FOR DOCX EXPORT
  // ==========================================================================
  function buildFullHTML(D, S, chartImages) {
    var css = "body{font-family:" + S.font + ";color:" + S.text + ";font-size:12pt;line-height:1.6;margin:40px;max-width:8.5in}"
      + "h1{font-size:22pt;font-weight:700;color:" + S.text + ";border-bottom:3px solid " + S.primary + ";padding-bottom:8px;margin-bottom:4px}"
      + "h2{font-size:16pt;font-weight:600;color:" + S.text + ";border-bottom:2px solid " + S.primary + ";padding-bottom:4px;margin-top:28px}"
      + "h3{font-size:13pt;font-weight:600;color:" + S.text + ";margin-top:18px}"
      + "h4{font-size:12pt;font-weight:600;color:" + S.secondary + "}"
      + "p{margin:8px 0}ul,ol{margin:8px 0 8px 20px}li{margin:4px 0}"
      + "table{border-collapse:collapse;width:100%;margin:12px 0;max-width:700px}"
      + "th{background:" + S.text + ";color:#fff;padding:8px 10px;text-align:left;font-weight:600;font-size:10pt}"
      + "td{padding:7px 10px;border-bottom:1px solid " + S.border + ";font-size:10pt;word-wrap:break-word}"
      + "tr:nth-child(even){background:" + S.subtle + "}"
      + ".kpi-strip{display:table;width:100%;margin:16px 0;max-width:700px}"
      + ".kpi-card{display:table-cell;background:" + S.subtle + ";border-left:4px solid " + S.primary + ";padding:12px 16px;width:25%;vertical-align:top}"
      + ".kpi-value{font-size:20pt;font-weight:700;color:" + S.primary + "}"
      + ".kpi-label{font-size:9pt;color:" + S.secondary + "}"
      + ".callout-info{background:#edf5ff;border-left:4px solid " + S.primary + ";padding:10px 14px;margin:12px 0}"
      + ".callout-warning{background:#fff8e1;border-left:4px solid " + S.warning + ";padding:10px 14px;margin:12px 0}"
      + ".callout-success{background:#defbe6;border-left:4px solid " + S.success + ";padding:10px 14px;margin:12px 0}"
      + ".callout-source{background:#f6f2ff;border-left:4px solid " + S.purple + ";padding:10px 14px;margin:12px 0}"
      + ".exhibit-label{font-size:10pt;font-weight:600;color:" + S.primary + "}"
      + ".chart-source{font-size:9pt;color:" + S.secondary + ";font-style:italic}"
      + ".source-tag{background:" + S.border + ";color:" + S.text + ";font-size:9pt;padding:1px 6px}"
      + ".doc-footer{border-top:2px solid " + S.border + ";padding-top:10px;margin-top:30px;font-size:9pt;color:" + S.secondary + "}"
      + ".subtitle{font-size:13pt;font-weight:500;color:" + S.primary + "}"
      + ".doc-meta{font-size:10pt;color:" + S.secondary + ";line-height:1.8}"
      + ".doc-meta span{display:inline-block;margin-right:24px}"
      + ".toc{margin:16px 0}.toc a{display:block;padding:4px 0;color:" + S.primary + ";text-decoration:none;border-bottom:1px dotted " + S.border + ";font-size:10pt}"
      + ".chart-container{margin:16px 0;max-width:700px}";

    var html = "<h1>" + D.meta.title + "</h1>"
      + '<div class="subtitle">' + D.meta.subtitle + "</div>"
      + '<div class="doc-meta">'
      + "<span>Date: " + D.meta.date + "</span>"
      + "<span>Audience: " + D.meta.audience + "</span>"
      + "<span>Document Type: " + D.meta.docType + "</span>"
      + "<span>Design Style: " + D.meta.style + "</span>"
      + "<span>Classification: " + (D.meta.classification || "Confidential") + "</span>"
      + "</div>";

    // TOC
    html += '<h2>Table of Contents</h2><div class="toc">';
    D.sections.forEach(function (sec) { html += '<a href="#' + sec.id + '">' + sec.title + "</a>"; });
    html += "</div>";

    // KPIs
    if (D.kpis && D.kpis.length) {
      html += '<div class="kpi-strip">';
      D.kpis.forEach(function (k, i) {
        var c = k.color || S.chartColors[i] || S.primary;
        html += '<div class="kpi-card" style="border-left-color:' + c + '">'
          + '<div class="kpi-value" style="color:' + c + '">' + k.value + "</div>"
          + '<div class="kpi-label">' + k.label + "</div></div>";
      });
      html += "</div>";
    }

    // Sections
    var chartIdx = 0;
    D.sections.forEach(function (sec) {
      html += '<h2 id="' + sec.id + '">' + sec.title + "</h2>";
      sec.content.forEach(function (item) {
        switch (item.type) {
          case "p": html += "<p>" + item.text + "</p>"; break;
          case "h3": html += "<h3>" + item.text + "</h3>"; break;
          case "h4": html += "<h4>" + item.text + "</h4>"; break;
          case "ul": html += "<ul>" + item.items.map(function (x) { return "<li>" + x + "</li>"; }).join("") + "</ul>"; break;
          case "ol": html += "<ol>" + item.items.map(function (x) { return "<li>" + x + "</li>"; }).join("") + "</ol>"; break;
          case "callout":
            html += '<div class="callout-' + item.style + '"><strong>'
              + (item.style === "info" ? "Key Insight:" : item.style === "warning" ? "Important:" : "Highlight:")
              + "</strong> " + item.text + "</div>"; break;
          case "table":
            if (item.caption) html += '<p class="exhibit-label">' + item.caption + "</p>";
            html += "<table><thead><tr>" + item.headers.map(function (h) { return "<th>" + h + "</th>"; }).join("") + "</tr></thead><tbody>";
            item.rows.forEach(function (r) {
              html += "<tr>" + r.map(function (c) { return "<td>" + c + "</td>"; }).join("") + "</tr>";
            });
            html += "</tbody></table>";
            if (item.source) html += '<p class="chart-source">Source: ' + item.source + "</p>";
            break;
          case "chart":
            if (item.caption) html += '<p class="exhibit-label">' + item.caption + "</p>";
            html += '<div class="chart-container">';
            if (chartImages && chartImages[chartIdx]) {
              html += '<img src="' + chartImages[chartIdx] + '" style="max-width:680px;width:100%;height:auto">';
            }
            html += "</div>";
            if (item.source) html += '<p class="chart-source">Source: ' + item.source + "</p>";
            chartIdx++;
            break;
        }
      });
    });

    html += '<div class="doc-footer">' + D.meta.title + " -- Confidential -- IBM Corporation "
      + new Date().getFullYear() + "</div>";

    return '<!DOCTYPE html><html><head><meta charset="UTF-8"><style>'
      + css + "@page{size:8.5in 11in;margin:1in}img{max-width:680px}"
      + "</style></head><body>" + html + "</body></html>";
  }

  // ==========================================================================
  // CHART HELPERS
  // ==========================================================================
  function getAllCharts(D) {
    var charts = [];
    D.sections.forEach(function (sec) {
      sec.content.forEach(function (item) {
        if (item.type === "chart") charts.push(item);
      });
    });
    return charts;
  }

  function renderChartsToImages(D, S, callback) {
    var charts = getAllCharts(D);
    if (!charts.length) return callback([]);

    var images = [];
    var done = 0;
    var container = document.createElement("div");
    container.style.cssText = "position:absolute;left:-9999px;top:-9999px";
    document.body.appendChild(container);

    if (typeof ChartDataLabels !== "undefined") {
      Chart.register(ChartDataLabels);
    }
    Chart.defaults.font.family = S.font;
    Chart.defaults.color = S.text;

    charts.forEach(function (item, idx) {
      var canvas = document.createElement("canvas");
      canvas.width = 700;
      canvas.height = 400;
      container.appendChild(canvas);

      var isPie = item.chartType === "pie" || item.chartType === "doughnut";
      var isHBar = item.chartType === "horizontalBar" || item.chartType === "hbar";
      var type = isHBar ? "bar" : (item.chartType === "column" ? "bar" : (item.chartType === "area" ? "line" : item.chartType));

      var datasets = item.datasets.map(function (ds, si) {
        var base = {
          label: ds.label || "",
          data: ds.data,
          backgroundColor: isPie ? S.chartColors.slice(0, ds.data.length) : S.chartColors[si],
          borderColor: isPie ? "#fff" : S.chartColors[si],
          borderWidth: isPie ? 2 : 2,
          fill: item.chartType === "area"
        };
        if (!isPie) base.borderRadius = 4;
        return base;
      });

      new Chart(canvas, {
        type: type || "bar",
        data: { labels: item.labels, datasets: datasets },
        options: {
          indexAxis: isHBar ? "y" : "x",
          responsive: false,
          animation: false,
          plugins: {
            legend: { display: !isPie || item.datasets[0].data.length <= 8, position: "bottom" },
            datalabels: {
              display: isPie,
              color: "#fff",
              font: { weight: "bold", size: 11 },
              formatter: function (v, ctx) {
                if (!isPie) return "";
                var sum = ctx.dataset.data.reduce(function (a, b) { return a + b; }, 0);
                return Math.round(v / sum * 100) + "%";
              }
            }
          },
          scales: isPie ? {} : {
            x: { grid: { color: S.border } },
            y: { grid: { color: S.border }, beginAtZero: true }
          }
        },
        plugins: typeof ChartDataLabels !== "undefined" ? [ChartDataLabels] : []
      });

      setTimeout(function () {
        try { images[idx] = canvas.toDataURL("image/png"); } catch (e) { images[idx] = ""; }
        done++;
        if (done === charts.length) {
          container.remove();
          callback(images);
        }
      }, 200);
    });
  }

  // ==========================================================================
  // PROGRESS BAR
  // ==========================================================================
  function setProgress(pct, text) {
    var bar = document.getElementById("progressBar");
    var fill = document.getElementById("progressFill");
    var status = document.getElementById("statusText");
    if (bar) bar.style.display = "block";
    if (fill) fill.style.width = pct + "%";
    if (status) status.textContent = text;
  }

  // ==========================================================================
  // DOWNLOAD HANDLER
  // ==========================================================================
  function handleDownload() {
    var D = window.DOC_DATA;
    var S = D.style;
    var btn = document.getElementById("downloadBtn");
    btn.disabled = true;
    btn.textContent = "Generating...";
    setProgress(10, "Loading libraries...");

    setTimeout(function () {
      if (typeof htmlDocx === "undefined" || typeof saveAs === "undefined") {
        btn.textContent = "Error: Libraries not loaded";
        btn.style.background = "#fa4d56";
        setProgress(0, "CDN libraries failed to load. Check network.");
        setTimeout(function () {
          btn.textContent = "Download as DOCX";
          btn.style.background = S.primary;
          btn.disabled = false;
        }, 3000);
        return;
      }
      setProgress(30, "Rendering charts...");
      renderChartsToImages(D, S, function (chartImages) {
        setProgress(60, "Building document...");
        setTimeout(function () {
          try {
            var fullHTML = buildFullHTML(D, S, chartImages);
            setProgress(80, "Converting to DOCX...");
            setTimeout(function () {
              var blob = htmlDocx.asBlob(fullHTML, {
                orientation: "portrait",
                margins: { top: 1440, right: 1440, bottom: 1440, left: 1440 }
              });
              saveAs(blob, D.meta.filename);
              setProgress(100, "Download complete!");
              btn.textContent = "Downloaded!";
              btn.style.background = "#24a148";
              setTimeout(function () {
                btn.textContent = "Download as DOCX";
                btn.style.background = S.primary;
                btn.disabled = false;
              }, 3000);
            }, 100);
          } catch (e) {
            console.error("DOCX error:", e);
            btn.textContent = "Error - Try Again";
            btn.style.background = "#fa4d56";
            setProgress(0, "Error: " + e.message);
            setTimeout(function () {
              btn.textContent = "Download as DOCX";
              btn.style.background = S.primary;
              btn.disabled = false;
            }, 3000);
          }
        }, 100);
      });
    }, 500);
  }

  // ==========================================================================
  // PREVIEW HANDLER
  // ==========================================================================
  function handlePreview() {
    var D = window.DOC_DATA;
    var S = D.style;
    var frame = document.getElementById("previewFrame");
    if (frame.style.display === "block") {
      frame.style.display = "none";
      document.getElementById("previewBtn").textContent = "Full Preview";
      return;
    }
    document.getElementById("previewBtn").textContent = "Generating preview...";
    renderChartsToImages(D, S, function (chartImages) {
      var fullHTML = buildFullHTML(D, S, chartImages);
      frame.innerHTML = fullHTML.replace(/<!DOCTYPE[^>]*>/i, "").replace(/<\/?html>/gi, "").replace(/<head>[\s\S]*?<\/head>/i, "");
      frame.style.display = "block";
      var styleMatch = fullHTML.match(/<style>([\s\S]*?)<\/style>/);
      if (styleMatch) {
        var styleEl = document.createElement("style");
        styleEl.textContent = ".preview-frame " + styleMatch[1].replace(/body/g, ".preview-frame").replace(/@page[^}]*}/g, "");
        document.head.appendChild(styleEl);
      }
      document.getElementById("previewBtn").textContent = "Hide Preview";
    });
  }

  // ==========================================================================
  // INITIALIZATION
  // ==========================================================================
  function init() {
    var D = window.DOC_DATA;
    if (!D) {
      console.error("DocxEngine: window.DOC_DATA is not defined.");
      return;
    }
    var S = resolveStyle(D);
    populatePreview(D, S);

    var dlBtn = document.getElementById("downloadBtn");
    if (dlBtn) dlBtn.addEventListener("click", handleDownload);
    var pvBtn = document.getElementById("previewBtn");
    if (pvBtn) pvBtn.addEventListener("click", handlePreview);
  }

  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", init);
  } else {
    init();
  }

  // Expose public API
  window.DocxEngine = {
    init: init,
    buildFullHTML: buildFullHTML,
    renderChartsToImages: renderChartsToImages,
    STYLES: STYLES,
    resolveStyle: resolveStyle
  };
})();
