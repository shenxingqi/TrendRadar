(() => {
  "use strict";

  const REVENUE_ALIASES = ["营业收入", "收入", "净收入", "销售额", "营收", "主营业务收入"];
  const PROFIT_ALIASES = ["营业利润", "利润", "净利润", "利润总额", "经营利润"];
  const SKIP_RATE_ALIASES = new Set([
    ...REVENUE_ALIASES,
    ...PROFIT_ALIASES,
    "毛利",
    "毛利润",
    "毛利率",
    "费用合计",
    "成本合计",
    "合计",
    "小计",
  ]);

  const REQUIRED_HEADERS = ["渠道", "科目", "本期实际", "本期目标", "去年同期"];
  const HEADER_ALIASES = {
    渠道: ["渠道", "channel", "销售渠道", "平台"],
    科目: ["科目", "项目", "费用项", "item", "线条", "科目名称"],
    本期实际: ["本期实际", "实际", "本期", "实际数", "actual"],
    本期目标: ["本期目标", "目标", "预算", "计划", "target", "budget"],
    去年同期: ["去年同期", "同期", "上年同期", "去年", "yoy", "prior"],
  };

  const state = {
    rows: [],
    channels: [],
    fileName: "",
  };

  const els = {
    uploadStage: document.getElementById("uploadStage"),
    fileInput: document.getElementById("fileInput"),
    uploadError: document.getElementById("uploadError"),
    workspace: document.getElementById("workspace"),
    channelSelect: document.getElementById("channelSelect"),
    fileName: document.getElementById("fileName"),
    rowCount: document.getElementById("rowCount"),
    analysisTitle: document.getElementById("analysisTitle"),
    analysisSubtitle: document.getElementById("analysisSubtitle"),
    kpiGrid: document.getElementById("kpiGrid"),
    factorList: document.getElementById("factorList"),
    insights: document.getElementById("insights"),
    loadSampleBtn: document.getElementById("loadSampleBtn"),
  };

  function showError(message) {
    els.uploadError.hidden = !message;
    els.uploadError.textContent = message || "";
  }

  function normalizeHeader(value) {
    return String(value ?? "")
      .trim()
      .toLowerCase()
      .replace(/\s+/g, "");
  }

  function mapHeaders(headers) {
    const normalized = headers.map((h) => ({ raw: h, key: normalizeHeader(h) }));
    const mapping = {};

    for (const [canonical, aliases] of Object.entries(HEADER_ALIASES)) {
      const aliasKeys = aliases.map((a) => normalizeHeader(a));
      const found = normalized.find((h) => aliasKeys.includes(h.key));
      if (found) mapping[canonical] = found.raw;
    }

    const missing = REQUIRED_HEADERS.filter((h) => !mapping[h]);
    if (missing.length) {
      throw new Error(`缺少必要列：${missing.join("、")}。请使用模板列名或同义列名。`);
    }
    return mapping;
  }

  function toNumber(value) {
    if (typeof value === "number" && Number.isFinite(value)) return value;
    if (value == null || value === "") return 0;
    const cleaned = String(value).replace(/[,￥¥%\s]/g, "").replace(/（/g, "(").replace(/）/g, ")");
    const n = Number(cleaned);
    return Number.isFinite(n) ? n : 0;
  }

  function parseSheetRows(matrix) {
    if (!matrix.length) throw new Error("表格为空。");
    const headers = matrix[0].map((h) => String(h ?? "").trim());
    const mapping = mapHeaders(headers);
    const rows = [];

    for (let i = 1; i < matrix.length; i += 1) {
      const line = matrix[i];
      if (!line || line.every((cell) => cell == null || String(cell).trim() === "")) continue;

      const get = (canonical) => {
        const idx = headers.indexOf(mapping[canonical]);
        return idx >= 0 ? line[idx] : "";
      };

      const channel = String(get("渠道") ?? "").trim();
      const item = String(get("科目") ?? "").trim();
      if (!channel || !item) continue;

      rows.push({
        channel,
        item,
        actual: toNumber(get("本期实际")),
        target: toNumber(get("本期目标")),
        prior: toNumber(get("去年同期")),
      });
    }

    if (!rows.length) throw new Error("未解析到有效数据行。");
    return rows;
  }

  function parseWorkbook(arrayBuffer) {
    const workbook = XLSX.read(arrayBuffer, { type: "array", raw: false });
    const sheetName = workbook.SheetNames[0];
    if (!sheetName) throw new Error("Excel 中没有工作表。");
    const sheet = workbook.Sheets[sheetName];
    const matrix = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: "" });
    return parseSheetRows(matrix);
  }

  function parseCsvText(text) {
    const workbook = XLSX.read(text, { type: "string" });
    const sheet = workbook.Sheets[workbook.SheetNames[0]];
    const matrix = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: "" });
    return parseSheetRows(matrix);
  }

  async function readFile(file) {
    const buffer = await file.arrayBuffer();
    const name = file.name.toLowerCase();
    if (name.endsWith(".csv")) {
      const text = new TextDecoder("utf-8").decode(buffer);
      return parseCsvText(text);
    }
    return parseWorkbook(buffer);
  }

  function findItem(rows, aliases) {
    const aliasSet = new Set(aliases);
    return rows.find((r) => aliasSet.has(r.item)) || null;
  }

  function pct(numerator, denominator) {
    if (!denominator) return null;
    return numerator / denominator;
  }

  function formatPercent(ratio, digits = 1) {
    if (ratio == null || !Number.isFinite(ratio)) return "—";
    const sign = ratio > 0 ? "+" : "";
    return `${sign}${(ratio * 100).toFixed(digits)}%`;
  }

  function formatAchievement(ratio) {
    if (ratio == null || !Number.isFinite(ratio)) return "—";
    return `${(ratio * 100).toFixed(1)}%`;
  }

  function formatMoney(n) {
    if (!Number.isFinite(n)) return "—";
    const abs = Math.abs(n);
    const sign = n < 0 ? "-" : "";
    if (abs >= 100000000) return `${sign}${(abs / 100000000).toFixed(2)}亿`;
    if (abs >= 10000) return `${sign}${(abs / 10000).toFixed(1)}万`;
    return `${sign}${abs.toLocaleString("zh-CN", { maximumFractionDigits: 0 })}`;
  }

  function formatBp(deltaRate) {
    if (deltaRate == null || !Number.isFinite(deltaRate)) return "—";
    const bp = deltaRate * 10000;
    const sign = bp > 0 ? "+" : "";
    return `${sign}${bp.toFixed(0)} bp`;
  }

  function toneClass(value, { higherIsBetter = true } = {}) {
    if (value == null || !Number.isFinite(value)) return "is-neutral";
    const good = higherIsBetter ? value >= 0 : value <= 0;
    if (Math.abs(value) < 1e-9) return "is-neutral";
    return good ? "is-good" : "is-bad";
  }

  function analyzeChannel(channel) {
    const rows = state.rows.filter((r) => r.channel === channel);
    const revenue = findItem(rows, REVENUE_ALIASES);
    const profit = findItem(rows, PROFIT_ALIASES);

    if (!revenue) {
      throw new Error(`渠道「${channel}」缺少收入科目（如：营业收入）。`);
    }
    if (!profit) {
      throw new Error(`渠道「${channel}」缺少利润科目（如：营业利润）。`);
    }

    const revenueAchievement = pct(revenue.actual, revenue.target);
    const revenueYoy = pct(revenue.actual - revenue.prior, revenue.prior);
    const profitAchievement = pct(profit.actual, profit.target);
    const profitYoy = pct(profit.actual - profit.prior, profit.prior);

    const factors = rows
      .filter((r) => !SKIP_RATE_ALIASES.has(r.item))
      .map((r) => {
        const rateActual = pct(r.actual, revenue.actual);
        const ratePrior = pct(r.prior, revenue.prior);
        const rateDelta =
          rateActual == null || ratePrior == null ? null : rateActual - ratePrior;
        const impact = rateDelta == null ? null : rateDelta * revenue.actual;
        return {
          item: r.item,
          actual: r.actual,
          prior: r.prior,
          rateActual,
          ratePrior,
          rateDelta,
          impact,
        };
      })
      .filter((f) => f.rateDelta != null)
      .sort((a, b) => Math.abs(b.rateDelta) - Math.abs(a.rateDelta));

    return {
      channel,
      revenue,
      profit,
      revenueAchievement,
      revenueYoy,
      profitAchievement,
      profitYoy,
      factors,
    };
  }

  function renderKpis(analysis) {
    const cards = [
      {
        label: "收入达成",
        value: formatAchievement(analysis.revenueAchievement),
        tone: toneClass(
          analysis.revenueAchievement == null ? null : analysis.revenueAchievement - 1,
          { higherIsBetter: true }
        ),
        sub: `实际 ${formatMoney(analysis.revenue.actual)} / 目标 ${formatMoney(analysis.revenue.target)}`,
      },
      {
        label: "收入同比",
        value: formatPercent(analysis.revenueYoy),
        tone: toneClass(analysis.revenueYoy, { higherIsBetter: true }),
        sub: `本期 ${formatMoney(analysis.revenue.actual)} · 同期 ${formatMoney(analysis.revenue.prior)}`,
      },
      {
        label: "利润达成",
        value: formatAchievement(analysis.profitAchievement),
        tone: toneClass(
          analysis.profitAchievement == null ? null : analysis.profitAchievement - 1,
          { higherIsBetter: true }
        ),
        sub: `实际 ${formatMoney(analysis.profit.actual)} / 目标 ${formatMoney(analysis.profit.target)}`,
      },
      {
        label: "利润同比",
        value: formatPercent(analysis.profitYoy),
        tone: toneClass(analysis.profitYoy, { higherIsBetter: true }),
        sub: `本期 ${formatMoney(analysis.profit.actual)} · 同期 ${formatMoney(analysis.profit.prior)}`,
      },
    ];

    els.kpiGrid.innerHTML = cards
      .map(
        (c) => `
      <article class="kpi">
        <p class="kpi-label">${c.label}</p>
        <p class="kpi-value ${c.tone}">${c.value}</p>
        <p class="kpi-sub">${c.sub}</p>
      </article>`
      )
      .join("");
  }

  function renderFactors(analysis) {
    const top = analysis.factors.slice(0, 8);
    if (!top.length) {
      els.factorList.innerHTML = `<div class="empty-factors">暂无可用费用科目用于费率分析。请在表中补充成本 / 费用行。</div>`;
      els.insights.innerHTML = "";
      return;
    }

    const maxAbs = Math.max(...top.map((f) => Math.abs(f.rateDelta)), 1e-9);

    els.factorList.innerHTML = top
      .map((f) => {
        const width = `${(Math.abs(f.rateDelta) / maxAbs) * 50}%`;
        const direction = f.rateDelta >= 0 ? "positive" : "negative";
        const tone = f.rateDelta > 0 ? "is-bad" : f.rateDelta < 0 ? "is-good" : "is-neutral";
        return `
        <div class="factor-row">
          <div class="factor-name">${escapeHtml(f.item)}</div>
          <div class="bar-track" title="费率变动 ${formatPercent(f.rateDelta, 2)}">
            <span class="bar-center"></span>
            <span class="bar-fill ${direction}" style="width:${width}"></span>
          </div>
          <div class="factor-meta">
            <strong class="${tone}">${formatBp(f.rateDelta)}</strong>
            <span>费率 ${(f.ratePrior * 100).toFixed(1)}% → ${(f.rateActual * 100).toFixed(1)}%</span><br/>
            <span>利润影响约 ${formatMoney(f.impact)}</span>
          </div>
        </div>`;
      })
      .join("");

    // Trigger bar animation on next frame
    requestAnimationFrame(() => {
      els.factorList.querySelectorAll(".bar-fill").forEach((el) => {
        const w = el.style.width;
        el.style.width = "0";
        requestAnimationFrame(() => {
          el.style.width = w;
        });
      });
    });

    const drag = top.filter((f) => f.rateDelta > 0).slice(0, 2);
    const help = top.filter((f) => f.rateDelta < 0).slice(0, 2);
    const bits = [];

    if (drag.length) {
      bits.push(
        `<div class="insight"><span class="dot"></span><div>费率上升拖累最大：${drag
          .map((f) => `<b>${escapeHtml(f.item)}</b>（${formatBp(f.rateDelta)}，约 ${formatMoney(f.impact)}）`)
          .join("、")}</div></div>`
      );
    }
    if (help.length) {
      bits.push(
        `<div class="insight"><span class="dot"></span><div>费率下降贡献最大：${help
          .map((f) => `<b>${escapeHtml(f.item)}</b>（${formatBp(f.rateDelta)}，约 ${formatMoney(f.impact)}）`)
          .join("、")}</div></div>`
      );
    }
    if (!bits.length) {
      bits.push(`<div class="insight"><span class="dot"></span><div>各费用费率同比变动很小，利润变化更多来自收入规模。</div></div>`);
    }

    els.insights.innerHTML = bits.join("");
  }

  function escapeHtml(str) {
    return String(str)
      .replaceAll("&", "&amp;")
      .replaceAll("<", "&lt;")
      .replaceAll(">", "&gt;")
      .replaceAll('"', "&quot;");
  }

  function refreshAnalysis() {
    const channel = els.channelSelect.value;
    if (!channel) return;

    try {
      const analysis = analyzeChannel(channel);
      els.analysisTitle.textContent = `${channel} · 利润分析`;
      els.analysisSubtitle.textContent = `基于已上传利润表自动计算达成、同比与费率驱动因素。`;
      renderKpis(analysis);
      renderFactors(analysis);
      showError("");
    } catch (err) {
      els.kpiGrid.innerHTML = "";
      els.factorList.innerHTML = `<div class="error-box">${escapeHtml(err.message)}</div>`;
      els.insights.innerHTML = "";
    }
  }

  function activateWorkspace(rows, fileName) {
    state.rows = rows;
    state.channels = [...new Set(rows.map((r) => r.channel))];
    state.fileName = fileName;

    els.channelSelect.innerHTML = state.channels
      .map((c) => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`)
      .join("");

    els.fileName.textContent = fileName;
    els.rowCount.textContent = `${rows.length} 行 · ${state.channels.length} 个渠道`;
    els.workspace.classList.add("is-visible");
    els.uploadStage.style.display = "none";
    refreshAnalysis();
  }

  async function handleFile(file) {
    if (!file) return;
    try {
      showError("");
      const rows = await readFile(file);
      activateWorkspace(rows, file.name);
    } catch (err) {
      showError(err.message || "文件解析失败。");
    }
  }

  async function loadSample() {
    try {
      showError("");
      const res = await fetch("./sample/channel-pl-template.csv");
      if (!res.ok) throw new Error("示例数据加载失败。");
      const text = await res.text();
      const rows = parseCsvText(text);
      activateWorkspace(rows, "channel-pl-template.csv（示例）");
    } catch (err) {
      showError(err.message || "示例数据加载失败。");
    }
  }

  // Drag & drop
  ["dragenter", "dragover"].forEach((evt) => {
    els.uploadStage.addEventListener(evt, (e) => {
      e.preventDefault();
      e.stopPropagation();
      els.uploadStage.classList.add("is-dragging");
    });
  });

  ["dragleave", "drop"].forEach((evt) => {
    els.uploadStage.addEventListener(evt, (e) => {
      e.preventDefault();
      e.stopPropagation();
      els.uploadStage.classList.remove("is-dragging");
    });
  });

  els.uploadStage.addEventListener("drop", (e) => {
    const file = e.dataTransfer?.files?.[0];
    handleFile(file);
  });

  els.fileInput.addEventListener("change", (e) => {
    const file = e.target.files?.[0];
    handleFile(file);
    e.target.value = "";
  });

  els.channelSelect.addEventListener("change", refreshAnalysis);
  els.loadSampleBtn.addEventListener("click", loadSample);
})();
