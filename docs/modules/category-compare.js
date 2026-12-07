/* ============================================================
   跨期对比模块：基于 榜单Data/Raw 原始文件做任意期对比、
   ASIN 异动追踪和 N 期趋势图（纯前端，期数动态扩展）
   ============================================================ */

(function () {
  "use strict";

  const W = window.Workbench;
  const XR = window.XlsxReader;
  const esc = W.esc;
  const fmtNum = W.fmtNum;

  let cachePromise = null;
  let cacheScope = null; // "other" = 「榜单分析-其他」页面的独立数据空间
  // 展示用名：其他品类页面取榜单文件名里的英文品类名，内部 key 仍用目录名
  const L = (name) => (window.CategoryDisplayName ? window.CategoryDisplayName(name, cacheScope) : name);
  let trendChart = null;
  let trendResizeBound = false;
  let collapseSeq = 0;
  let batchHidden = true;

  const TREND_DEFS = [
    ["avgPrice", "均价($)", "price"],
    ["ratingMedian", "评分中位", "num"],
    ["reviewTotal", "评论总量", "int"],
    ["dailySales", "日销(估算)", "int"],
    ["top3Share", "Top3品牌商品数占比", "pct"],
    ["newShare", "新品占比(上架≤90天)", "pct"],
  ];

  function metricText(v, kind) {
    if (v == null || isNaN(v)) return "-";
    if (kind === "pct") return Number(v).toFixed(2) + "%";
    if (kind === "price") return "$" + Number(v).toFixed(2);
    if (kind === "int") return Math.round(v).toLocaleString("zh-CN");
    return Number(v).toFixed(2);
  }

  function deltaText(d, kind) {
    if (d == null || isNaN(d)) return '<span class="hint">—</span>';
    if (Math.abs(d) < 0.0001) return '<span class="hint">持平</span>';
    const color = d > 0 ? "var(--down)" : "var(--ok)";
    const sign = d > 0 ? "+" : "-";
    return `<span style="color:${color};font-weight:600">${sign}${metricText(Math.abs(d), kind)}</span>`;
  }

  function median(arr) {
    if (!arr.length) return null;
    const s = [...arr].sort((a, b) => a - b);
    const m = Math.floor(s.length / 2);
    return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2;
  }

  function compareStats(products) {
    const n = products.length;
    const nums = (key) => products.map((p) => p[key]).filter((v) => v != null);
    const sum = (a) => a.reduce((x, y) => x + y, 0);
    const avg = (a) => (a.length ? sum(a) / a.length : null);
    const prices = nums("price");
    const ratings = nums("rating");
    const reviews = nums("reviews");
    const sales = nums("monthSales");
    const bsrs = nums("bsrSmall");
    const brandMap = {};
    products.forEach((p) => {
      const b = String(p.brand || "").trim();
      if (b) brandMap[b] = (brandMap[b] || 0) + 1;
    });
    const top3 = Object.values(brandMap).sort((a, b) => b - a).slice(0, 3).reduce((a, b) => a + b, 0);
    const dayVals = products.map((p) => p.days).filter((v) => v != null);
    const newShare = n && dayVals.length ? (dayVals.filter((d) => d <= 90).length / n) * 100 : null;
    return {
      n,
      avgPrice: avg(prices),
      medianPrice: median(prices),
      ratingMedian: median(ratings),
      reviewTotal: sum(reviews),
      salesTotal: sum(sales),
      dailySales: Math.round(sum(sales) / 30),
      bsrMedian: median(bsrs),
      top3Share: n ? (top3 / n) * 100 : 0,
      newShare,
    };
  }

  async function loadCache(onProgress) {
    if (cachePromise) return cachePromise;
    cachePromise = (async () => {
      const data = { categories: await window.CategoryFetchCats(cacheScope) };
      const cats = data.categories || [];
      const files = [];
      cats.forEach((c) => (c.all || []).forEach((f) => files.push({ cat: c.name, name: f.name })));
      const byKey = {};
      const warnings = [];

      for (let i = 0; i < files.length; i++) {
        const f = files[i];
        if (onProgress) onProgress(i + 1, files.length);
        const m = f.name.match(/^(BSR|NEW)\(.+\)-(\d+)-US-(\d{8})(?:\s*\(\d+\))?\.(?:xlsx|csv)$/i);
        if (!m) continue;
        const type = m[1].toUpperCase();
        const date = m[3];
        try {
          const resp = await fetch("/api/raw?dir=raw&file=" + encodeURIComponent((cacheScope === "other" ? "榜单-其他/" : "榜单/") + f.cat + "/" + f.name));
          if (!resp.ok) continue;
          const parsed = await XR.readFile({ name: f.name, arrayBuffer: await resp.arrayBuffer() });
          const sheet = parsed.sheets.find((s) => s.rows.length > 2) || parsed.sheets[0];
          const { headers, rows } = XR.table(sheet);
          const cols = {
            title: headers.findIndex((h) => /标题|title/i.test(String(h))),
            asin: headers.findIndex((h) => /^asin$|asin码|商品编码/i.test(String(h))),
            brand: headers.findIndex((h) => /品牌|brand/i.test(String(h))),
            price: headers.findIndex((h) => /^价格|^price|^售价/i.test(String(h))),
            reviews: headers.findIndex((h) => /^评分数$|^评论数$|^评论$|reviews?$/i.test(String(h))),
            rating: headers.findIndex((h) => /^评分$|^rating$|^星级$/i.test(String(h))),
            monthSales: headers.findIndex((h) => /^月销量$|^月销$|month.*sale/i.test(String(h))),
            days: headers.findIndex((h) => /^上架天数$|^上架$|days? ?on ?amazon/i.test(String(h))),
            bsrBig: headers.findIndex((h) => /^大类bsr$/i.test(String(h))),
            bsrSmall: headers.findIndex((h) => /^小类bsr$/i.test(String(h))),
            image: headers.findIndex((h) => /^商品主图$|^主图$/i.test(String(h))),
            listed: headers.findIndex((h) => /^上架时间$|^listing ?date|street ?date/i.test(String(h))),
            parentAsin: headers.findIndex((h) => /^父ASIN$/i.test(String(h))),
            detailUrl: headers.findIndex((h) => /商品详情页链接|详情页链接/i.test(String(h))),
          };
          const get = (idx, r) => (idx >= 0 ? r[idx] : "");
          const rawProducts = rows.map((r, i) => ({
            rank: i + 1,
            title: String(get(cols.title, r) || ""),
            asin: String(get(cols.asin, r) || "").trim(),
            brand: String(get(cols.brand, r) || "").trim(),
            price: XR.num(get(cols.price, r)),
            reviews: XR.num(get(cols.reviews, r)),
            rating: XR.num(get(cols.rating, r)),
            monthSales: XR.num(get(cols.monthSales, r)),
            days: XR.num(get(cols.days, r)),
            bsrBig: XR.num(get(cols.bsrBig, r)),
            bsrSmall: XR.num(get(cols.bsrSmall, r)),
            image: String(get(cols.image, r) || "").trim(),
            listed: String(get(cols.listed, r) || "").trim(),
            parentAsin: String(get(cols.parentAsin, r) || "").trim(),
            detailUrl: String(get(cols.detailUrl, r) || "").trim(),
          })).filter((p) => p.title);
          // 多变体：父ASIN优先，子ASIN/详情页ASIN兜底，多键综合判断同一链接
          const byListing = new Map();
          for (const p of rawProducts) {
            const dp = (p.detailUrl.match(/\/dp\/([A-Z0-9]+)/i) || [])[1] || "";
            p.detailAsin = dp;
            const listingKey = p.parentAsin || dp || p.asin;
            p.listingKey = listingKey;
            const old = byListing.get(listingKey);
            if (!old || p.rank < old.rank) byListing.set(listingKey, p);
          }
          const products = Array.from(byListing.values()).sort((a, b) => a.rank - b.rank);
          byKey[`${date}|${f.cat}|${type}`] = { date, cat: f.cat, type, name: f.name, products };
        } catch (e) {
          warnings.push(`${L(f.cat)} ${type} ${date} 解析失败: ${e.message || e}`);
        }
      }

      const periods = Array.from(new Set(files.map((f) => (f.name.match(/(\d{8})/) || [""])[0]).filter(Boolean)))
        .sort((a, b) => b.localeCompare(a));
      const catsWithFiles = new Set(files.map((f) => f.cat));
      periods.forEach((date) => cats.forEach((c) => {
        if (!catsWithFiles.has(c.name)) return; // 空品类（尚未上传任何文件）不参与对比，不报缺失
        ["BSR", "NEW"].forEach((type) => {
          if (!byKey[`${date}|${c.name}|${type}`]) {
            warnings.push(`${L(c.name)} ${type === "NEW" ? "新品榜" : "热卖榜"} ${date} 数据缺失`);
          }
        });
      }));
      return { cats: cats.map((c) => c.name), periods, byKey, warnings };
    })();
    return cachePromise;
  }

  function rankMoves(cache, baseDate, curDate, cat, type) {
    const baseEntry = cache.byKey[`${baseDate}|${cat}|${type}`];
    const curEntry = cache.byKey[`${curDate}|${cat}|${type}`];
    const baseProducts = baseEntry ? baseEntry.products : [];
    const curProducts = curEntry ? curEntry.products : [];
    const buildIndex = (products) => {
      const byParent = new Map();
      const byDetail = new Map();
      const byChild = new Map();
      const add = (map, key, p) => {
        if (!key) return;
        const old = map.get(key);
        if (!old || p.rank < old.rank) map.set(key, p);
      };
      products.forEach((p) => {
        add(byParent, p.parentAsin, p);
        add(byDetail, p.detailAsin, p);
        add(byChild, p.asin, p);
      });
      return { byParent, byDetail, byChild };
    };
    const matchPrev = (p, idx) => idx.byParent.get(p.parentAsin) || idx.byChild.get(p.asin) || idx.byDetail.get(p.detailAsin) || null;
    const baseIdx = buildIndex(baseProducts);
    const curIdx = buildIndex(curProducts);
    const newIn = [];
    const dropped = [];
    const rises = [];
    const drops = [];
    curProducts.forEach((p) => {
      const b = matchPrev(p, baseIdx);
      if (!b) {
        newIn.push({ ...p, curRank: p.rank, prevRank: null });
        return;
      }
      const diff = b.rank - p.rank;
      const pct = b.rank ? Math.abs(diff) / b.rank : 0;
      if (diff >= 10 && pct >= 0.2) rises.push({ ...p, curRank: p.rank, prevRank: b.rank, diff });
      else if (diff <= -10 && pct >= 0.2) drops.push({ ...p, curRank: p.rank, prevRank: b.rank, diff });
    });
    baseProducts.forEach((p) => {
      if (!matchPrev(p, curIdx)) dropped.push({ ...p, curRank: null, prevRank: p.rank });
    });
    rises.sort((a, b) => b.diff - a.diff);
    drops.sort((a, b) => a.diff - b.diff);
    return { newIn, dropped, rises, drops };
  }

  function movesTable(title, list) {
    if (!list.length) return `<div class="hint" style="margin:6px 0">${esc(title)}：0 个</div>`;
    const toggleId = "cp-" + (++collapseSeq);
    const headers = ["主图", "ASIN", "现排名", "前排名", "变化", "品牌", "标题", "价格", "评分", "评论"];
    const rows = list.map((p) => [
      p.image || "",
      p.asin || p.listingKey || "",
      p.curRank != null ? p.curRank : "-",
      p.prevRank != null ? p.prevRank : "-",
      p.diff != null ? (p.diff > 0 ? "+" + p.diff : p.diff) : (p.curRank == null ? "跌出" : "新进"),
      p.brand || "",
      (p.title || "").slice(0, 40),
      p.price != null ? p.price : "",
      p.rating != null ? p.rating : "",
      p.reviews != null ? p.reviews : "",
    ]);
    return `
      <div style="margin:8px 0">
        <div style="display:flex;justify-content:space-between;align-items:center;margin:6px 0">
          <div style="font-weight:700">${esc(title)}（${list.length}）</div>
          <button class="btn btn-sm" type="button" data-collapse-toggle="${toggleId}" aria-expanded="true">
            <i data-lucide="EyeOff"></i><span>隐藏</span>
          </button>
        </div>
        <div data-collapse-target="${toggleId}">${tableHtml(headers, rows)}</div>
      </div>`;
  }

  function bindCollapse(body) {
    body.querySelectorAll("[data-collapse-toggle]").forEach((btn) => {
      if (btn.dataset.bound) return;
      btn.dataset.bound = "1";
      btn.addEventListener("click", () => {
        const target = body.querySelector(`[data-collapse-target="${btn.dataset.collapseToggle}"]`);
        if (!target) return;
        const hidden = target.style.display === "none";
        target.style.display = hidden ? "" : "none";
        btn.setAttribute("aria-expanded", String(!hidden));
        btn.innerHTML = hidden
          ? `<i data-lucide="EyeOff"></i><span>隐藏</span>`
          : `<i data-lucide="Eye"></i><span>显示</span>`;
        syncBatchButton(body);
      });
    });
  }

  function setAllCollapsed(body, hide) {
    batchHidden = hide;
    body.querySelectorAll('[data-collapse-target^="cp-"]').forEach((el) => {
      el.style.display = hide ? "none" : "";
    });
    body.querySelectorAll("[data-collapse-toggle]").forEach((btn) => {
      const target = body.querySelector(`[data-collapse-target="${btn.dataset.collapseToggle}"]`);
      const collapsed = target ? target.style.display === "none" : false;
      btn.setAttribute("aria-expanded", String(!collapsed));
      btn.innerHTML = collapsed
        ? `<i data-lucide="Eye"></i><span>显示</span>`
        : `<i data-lucide="EyeOff"></i><span>隐藏</span>`;
    });
    const allBtn = body.querySelector("#cc-hide-all");
    if (allBtn) {
      allBtn.innerHTML = hide
        ? `<i data-lucide="Eye"></i><span>批量显示产品表</span>`
        : `<i data-lucide="EyeOff"></i><span>批量隐藏产品表</span>`;
    }
    W.initIcons(body);
  }

  function syncBatchButton(body) {
    const targets = Array.from(body.querySelectorAll('[data-collapse-target^="cp-"]'));
    batchHidden = targets.length > 0 && targets.every((el) => el.style.display === "none");
    const allBtn = body.querySelector("#cc-hide-all");
    if (allBtn) {
      allBtn.innerHTML = batchHidden
        ? `<i data-lucide="Eye"></i><span>批量显示产品表</span>`
        : `<i data-lucide="EyeOff"></i><span>批量隐藏产品表</span>`;
    }
    W.initIcons(body);
  }

  function tableHtml(headers, rows) {
    const imgCols = headers.map((h, ci) => (/主图|图片/.test(String(h)) ? ci : -1)).filter((ci) => ci >= 0);
    const asinCol = headers.findIndex((h) => /^asin$/i.test(String(h).trim()));
    const cell = (r, ci) => {
      const v = r[ci] || "";
      if (imgCols.includes(ci)) {
        const asin = asinCol >= 0 ? String(r[asinCol] || "").trim() : "";
        if (/^(https?:\/\/|data:image\/)/i.test(String(v))) {
          return `<a href="https://www.amazon.com/dp/${encodeURIComponent(asin)}" target="_blank" rel="noopener" title="${esc(asin || "查看商品")}"><img src="${esc(v)}" alt="${esc(asin || "商品")}" loading="lazy" style="width:40px;height:40px;object-fit:cover;border-radius:6px;display:block" /></a>`;
        }
        return asin ? `<a href="https://www.amazon.com/dp/${encodeURIComponent(asin)}" target="_blank" rel="noopener">${esc(asin)}</a>` : esc(v);
      }
      return esc(v);
    };
    return `
      <div class="table-wrap" style="margin:6px 0 10px">
        <table class="data-table">
          <thead><tr>${headers.map((h) => `<th>${esc(h)}</th>`).join("")}</tr></thead>
          <tbody>${rows.map((r) => `<tr>${headers.map((_, ci) => `<td>${cell(r, ci)}</td>`).join("")}</tr>`).join("")}</tbody>
        </table>
      </div>`;
  }

  function metricCard(cat, type, baseS, curS) {
    const typeLabel = type === "NEW" ? "新品榜 NEW" : "热卖榜 BSR";
    if (!baseS || !curS) {
      return `<div style="border:1px solid var(--line);border-radius:8px;padding:12px;background:var(--panel-2)">
        <div style="font-weight:700">${esc(L(cat))} · ${esc(typeLabel)}</div>
        <p class="hint">该组合数据缺失，无法对比</p>
      </div>`;
    }
    const defs = [
      ["产品数", "int", (s) => s.n],
      ["均价($)", "price", (s) => s.avgPrice],
      ["中位价($)", "price", (s) => s.medianPrice],
      ["评分中位", "num", (s) => s.ratingMedian],
      ["评论总量", "int", (s) => s.reviewTotal],
      ["月销合计", "int", (s) => s.salesTotal],
      ["Top3品牌商品数占比", "pct", (s) => s.top3Share],
      ["新品占比(≤90天)", "pct", (s) => s.newShare],
      ["小类BSR中位", "num", (s) => s.bsrMedian],
    ];
    return `
      <div style="border:1px solid var(--line);border-radius:8px;padding:12px;background:var(--panel-2)">
        <div style="font-weight:700;margin-bottom:8px">${esc(L(cat))} · ${esc(typeLabel)}</div>
        <div class="metric-grid">
          ${defs.map(([label, kind, fn]) => {
            const b = fn(baseS);
            const c = fn(curS);
            const d = (b == null || c == null) ? null : c - b;
            return `<div class="metric">
              <div class="m-label">${esc(label)}</div>
              <div class="m-value">${metricText(c, kind)}</div>
              <div class="m-sub">基线 ${metricText(b, kind)} · ${deltaText(d, kind)}</div>
            </div>`;
          }).join("")}
        </div>
      </div>`;
  }

  function compareTableHtml(cache, opts) {
    const cats = opts.cat === "全部" ? cache.cats : [opts.cat];
    const types = opts.type === "全部" ? ["BSR", "NEW"] : [opts.type];
    const defs = [
      ["产品数", "int", (s) => s.n],
      ["均价($)", "price", (s) => s.avgPrice],
      ["中位价($)", "price", (s) => s.medianPrice],
      ["评分中位", "num", (s) => s.ratingMedian],
      ["评论总量", "int", (s) => s.reviewTotal],
      ["月销合计", "int", (s) => s.salesTotal],
      ["Top3品牌商品数占比", "pct", (s) => s.top3Share],
      ["新品占比(≤90天)", "pct", (s) => s.newShare],
      ["小类BSR中位", "num", (s) => s.bsrMedian],
    ];
    const headers = ["类目/榜单", ...defs.map((d) => d[0])];
    const rows = [];
    cats.forEach((cat) => types.forEach((type) => {
      const label = `${L(cat)} ${type === "NEW" ? "新品" : "热卖"}`;
      const b = cache.byKey[`${opts.base}|${cat}|${type}`];
      const c = cache.byKey[`${opts.cur}|${cat}|${type}`];
      if (!b || !c) {
        rows.push(`<tr><td style="white-space:nowrap;font-weight:600">${esc(label)}</td><td colspan="${defs.length}" class="hint">数据缺失</td></tr>`);
        return;
      }
      const bs = compareStats(b.products);
      const cs = compareStats(c.products);
      rows.push(`<tr><td style="white-space:nowrap;font-weight:600">${esc(label)}</td>` + defs.map(([label2, kind, fn]) => {
        const bv = fn(bs);
        const cv = fn(cs);
        const d = (bv == null || cv == null) ? null : cv - bv;
        return `<td title="基线 ${metricText(bv, kind)}">
          <div style="font-size:12.5px">${metricText(cv, kind)}</div>
          <div style="font-size:11px">${deltaText(d, kind)}</div>
        </td>`;
      }).join("") + `</tr>`);
    }));
    return `
      <div class="table-wrap" style="max-height:480px;overflow:auto">
        <table class="data-table">
          <thead><tr>${headers.map((h) => `<th>${esc(h)}</th>`).join("")}</tr></thead>
          <tbody>${rows.join("")}</tbody>
        </table>
      </div>`;
  }

  function trendSvg(periods, combos, metricKey, cache) {
    const WIDTH = 640;
    const HEIGHT = 180;
    const PAD = 18;
    const colors = ["#2563eb", "#16a34a", "#d97706", "#dc2626", "#7c3aed", "#0891b2", "#db2777", "#65a30d", "#ca8a04", "#4f46e5"];
    const series = combos.map((combo, ci) => {
      const values = periods.map((date) => {
        const key = `${date}|${combo.cat}|${combo.type}`;
        const entry = cache.byKey[key];
        return entry ? compareStats(entry.products)[metricKey] : null;
      });
      return { combo, values, color: colors[ci % colors.length] };
    });
    const all = series.flatMap((s) => s.values.filter((v) => v != null));
    if (!all.length) return `<p class="hint">暂无趋势数据</p>`;
    const min = Math.min(...all);
    const max = Math.max(...all);
    const span = max - min || 1;
    const xAt = (i) => PAD + (periods.length > 1 ? (i * (WIDTH - PAD * 2)) / (periods.length - 1) : (WIDTH - PAD * 2) / 2);
    const yAt = (v) => PAD + (1 - (v - min) / span) * (HEIGHT - PAD * 2);
    const paths = series.map((s) => {
      let d = "";
      let started = false;
      s.values.forEach((v, i) => {
        if (v == null) { started = false; return; }
        d += `${started ? "L" : "M"}${xAt(i).toFixed(1)},${yAt(v).toFixed(1)} `;
        started = true;
      });
      return `<path d="${d}" fill="none" stroke="${s.color}" stroke-width="2" />`;
    }).join("");
    const points = series.map((s) => s.values.map((v, i) => v == null ? "" :
      `<circle cx="${xAt(i).toFixed(1)}" cy="${yAt(v).toFixed(1)}" r="3" fill="${s.color}"><title>${esc(periods[i].slice(0, 4) + "-" + periods[i].slice(4, 6) + "-" + periods[i].slice(6, 8))} ${esc(L(s.combo.cat))} ${s.combo.type === "NEW" ? "新品" : "热卖"} ${metricText(v, "num")}</title></circle>`
    ).join("")).join("");
    const xLabels = periods.map((p, i) => `<text x="${xAt(i).toFixed(1)}" y="${HEIGHT - 4}" text-anchor="middle" font-size="9" fill="#888">${esc(p.slice(2, 4) + "/" + p.slice(4, 6))}</text>`).join("");
    const legend = series.map((s) => {
      const missing = s.values.some((v) => v == null);
      return `<span style="color:${s.color};font-size:12px;white-space:nowrap">■ ${esc(L(s.combo.cat))} ${s.combo.type === "NEW" ? "新品" : "热卖"}${missing ? "（缺）" : ""}</span>`;
    }).join("");
    return `
      <div>
        <svg viewBox="0 0 ${WIDTH} ${HEIGHT}" style="width:100%;height:auto;max-height:220px">${paths}${points}${xLabels}</svg>
        <div style="display:flex;flex-wrap:wrap;gap:8px;margin-top:6px">${legend}</div>
      </div>`;
  }

  function trendTableHtml(periods, combos, metricKey, kind, cache) {
    const headers = ["对象", ...periods.map((p) => p.slice(0, 4) + "-" + p.slice(4, 6) + "-" + p.slice(6, 8))];
    const rows = combos.map((combo) => {
      const cells = periods.map((date) => {
        const entry = cache.byKey[`${date}|${combo.cat}|${combo.type}`];
        const v = entry ? compareStats(entry.products)[metricKey] : null;
        return `<td>${v == null ? `<span class="hint">缺</span>` : metricText(v, kind)}</td>`;
      });
      return `<tr><td style="white-space:nowrap">${esc(L(combo.cat))} ${combo.type === "NEW" ? "新品" : "热卖"}</td>${cells.join("")}</tr>`;
    });
    return `
      <div class="table-wrap" style="max-height:320px;overflow:auto;margin-bottom:8px">
        <table class="data-table">
          <thead><tr>${headers.map((h) => `<th>${esc(h)}</th>`).join("")}</tr></thead>
          <tbody>${rows.join("")}</tbody>
        </table>
      </div>`;
  }

  function trendPeriods(cache, range) {
    const all = cache.periods.slice().sort((a, b) => b.localeCompare(a));
    const n = range === "all" ? all.length : Math.min(Number(range) || 8, all.length);
    return all.slice(0, n).sort((a, b) => a.localeCompare(b));
  }

  function disposeTrendChart() {
    if (trendChart) {
      trendChart.dispose();
      trendChart = null;
    }
  }

  function mountTrendChart(body, cache, opts) {
    const el = body.querySelector("#cc-trend-chart");
    if (!el) return;
    disposeTrendChart();
    if (!window.echarts) {
      el.innerHTML = `<div class="hint">图表库未加载，请刷新页面</div>`;
      return;
    }
    const cats = opts.cat === "全部" ? cache.cats : [opts.cat];
    const types = opts.type === "全部" ? ["BSR", "NEW"] : [opts.type];
    const combos = [];
    cats.forEach((cat) => types.forEach((type) => combos.push({ cat, type })));
    const periods = trendPeriods(cache, opts.trendRange);
    const def = TREND_DEFS.find((d) => d[0] === opts.metric) || TREND_DEFS[0];
    const defKind = def[2];
    const colors = ["#2563eb", "#16a34a", "#d97706", "#dc2626", "#7c3aed", "#0891b2", "#db2777", "#65a30d", "#ca8a04", "#4f46e5"];
    const series = combos.map((combo, ci) => {
      const data = periods.map((date) => {
        const entry = cache.byKey[`${date}|${combo.cat}|${combo.type}`];
        const v = entry ? compareStats(entry.products)[def[0]] : null;
        return v == null ? null : Number(v.toFixed(2));
      });
      return {
        name: `${L(combo.cat)} ${combo.type === "NEW" ? "新品" : "热卖"}`,
        type: "line",
        smooth: true,
        connectNulls: false,
        data,
        color: colors[ci % colors.length],
        symbolSize: 6,
        emphasis: { focus: "series" },
      };
    });
    trendChart = window.echarts.init(el);
    trendChart.setOption({
      tooltip: {
        trigger: "axis",
        valueFormatter: (value) => (value == null ? "-" : defKind === "pct" ? Number(value).toFixed(2) + "%" : metricText(value, defKind)),
      },
      legend: { type: "scroll", bottom: 0 },
      grid: { left: 64, right: 24, top: 32, bottom: 56 },
      xAxis: { type: "category", data: periods.map((p) => p.slice(0, 4) + "-" + p.slice(4, 6) + "-" + p.slice(6, 8)), boundaryGap: false },
      yAxis: {
        type: "value",
        scale: true,
        axisLabel: { formatter: defKind === "pct" ? (v) => Number(v).toFixed(2) + "%" : undefined },
      },
      dataZoom: periods.length > 12
        ? [{ type: "inside" }, { type: "slider", height: 16, bottom: 24 }]
        : [],
      series,
    });
    if (!trendResizeBound) {
      trendResizeBound = true;
      window.addEventListener("resize", () => { if (trendChart) trendChart.resize(); });
    }
  }

  function trendChartsHtml(cache, opts) {
    const cats = opts.cat === "全部" ? cache.cats : [opts.cat];
    const types = opts.type === "全部" ? ["BSR", "NEW"] : [opts.type];
    const combos = [];
    cats.forEach((cat) => types.forEach((type) => combos.push({ cat, type })));
    const metric = opts.metric || "avgPrice";
    const trendRange = opts.trendRange || "8";
    const periods = trendPeriods(cache, trendRange);
    const def = TREND_DEFS.find((d) => d[0] === metric) || TREND_DEFS[0];
    if (!periods.length) return `<p class="hint">所选趋势区间无数据</p>`;
    return `
      <div id="cc-trend-section" style="border:1px solid var(--line);border-radius:8px;padding:12px;background:var(--panel-2);margin-bottom:10px">
        <div style="display:flex;flex-wrap:wrap;gap:12px;align-items:center;margin-bottom:8px">
          <label style="font-size:13px">趋势指标
            <select id="cc-metric" style="margin-left:6px;padding:6px 10px;border:1px solid var(--line);border-radius:6px;background:#fff;color:var(--ink)">
              ${TREND_DEFS.map((d) => `<option value="${esc(d[0])}" ${d[0] === metric ? "selected" : ""}>${esc(d[1])}</option>`).join("")}
            </select>
          </label>
          <label style="font-size:13px">周期范围
            <select id="cc-trend-range" style="margin-left:6px;padding:6px 10px;border:1px solid var(--line);border-radius:6px;background:#fff;color:var(--ink)">
              <option value="4" ${trendRange === "4" ? "selected" : ""}>近4期</option>
              <option value="8" ${trendRange === "8" ? "selected" : ""}>近8期</option>
              <option value="12" ${trendRange === "12" ? "selected" : ""}>近12期</option>
              <option value="all" ${trendRange === "all" ? "selected" : ""}>全部</option>
            </select>
          </label>
          <span class="tag">${esc(def[1])} · ${periods.length} 期</span>
        </div>
        <div id="cc-trend-chart" style="height:360px;width:100%"></div>
      </div>`;
  }

  function renderTrendSection(body, cache, opts) {
    const section = body.querySelector("#cc-trend-section");
    if (!section) return;
    section.innerHTML = trendChartsHtml(cache, opts);
    W.initIcons(body);
    mountTrendChart(body, cache, opts);
    bindTrendControls(body, cache, opts);
  }

  function bindTrendControls(body, cache, opts) {
    const metricSel = body.querySelector("#cc-metric");
    const rangeSel = body.querySelector("#cc-trend-range");
    if (metricSel) {
      metricSel.addEventListener("change", () => {
        renderTrendSection(body, cache, { ...opts, metric: metricSel.value, trendRange: rangeSel ? rangeSel.value : opts.trendRange });
      });
    }
    if (rangeSel) {
      rangeSel.addEventListener("change", () => {
        renderTrendSection(body, cache, { ...opts, metric: metricSel ? metricSel.value : opts.metric, trendRange: rangeSel.value });
      });
    }
  }

  async function render(body, scope) {
    const nextScope = scope === "other" ? "other" : null;
    if (cachePromise && cacheScope !== nextScope) cachePromise = null; // 切换页面时按 scope 重建缓存
    cacheScope = nextScope;
    body.innerHTML = `<div class="empty-state"><p>正在加载跨期对比…</p></div>`;
    try {
      const cache = await loadCache((done, total) => {
        body.innerHTML = `<div class="empty-state"><p>正在解析原始榜单 ${done}/${total}…</p></div>`;
      });
      if (!cache.periods.length) {
        body.innerHTML = `<div class="empty-state"><i data-lucide="FolderOpen"></i><p>榜单Data/Raw 暂无数据</p></div>`;
        W.initIcons(body);
        return;
      }
      const latest = cache.periods[0];
      const prev = cache.periods[1] || latest;
      body.innerHTML = `
        <div style="display:flex;flex-wrap:wrap;gap:12px;align-items:center;padding:12px 14px;border:1px solid var(--line);border-radius:8px;background:var(--panel-2);margin-bottom:12px">
          <label style="font-size:13px">基线期
            <select id="cc-base" style="margin-left:6px;padding:6px 10px;border:1px solid var(--line);border-radius:6px;background:#fff;color:var(--ink)">
              ${cache.periods.map((p) => `<option value="${esc(p)}" ${p === prev ? "selected" : ""}>${esc(p.slice(0, 4) + "-" + p.slice(4, 6) + "-" + p.slice(6, 8))}</option>`).join("")}
            </select>
          </label>
          <label style="font-size:13px">当期
            <select id="cc-cur" style="margin-left:6px;padding:6px 10px;border:1px solid var(--line);border-radius:6px;background:#fff;color:var(--ink)">
              ${cache.periods.map((p) => `<option value="${esc(p)}" ${p === latest ? "selected" : ""}>${esc(p.slice(0, 4) + "-" + p.slice(4, 6) + "-" + p.slice(6, 8))}</option>`).join("")}
            </select>
          </label>
          <label style="font-size:13px">类目
            <select id="cc-cat" style="margin-left:6px;padding:6px 10px;border:1px solid var(--line);border-radius:6px;background:#fff;color:var(--ink)">
              <option value="全部">全部</option>
              ${cache.cats.map((c) => `<option value="${esc(c)}">${esc(L(c))}</option>`).join("")}
            </select>
          </label>
          <label style="font-size:13px">榜单
            <select id="cc-type" style="margin-left:6px;padding:6px 10px;border:1px solid var(--line);border-radius:6px;background:#fff;color:var(--ink)">
              <option value="全部">全部</option>
              <option value="BSR">热卖榜 BSR</option>
              <option value="NEW">新品榜 NEW</option>
            </select>
          </label>
          <button class="btn btn-sm" type="button" id="cc-reload"><i data-lucide="RefreshCw"></i>重新加载数据</button>
          <button class="btn btn-sm" type="button" id="cc-hide-all"><i data-lucide="EyeOff"></i>批量隐藏产品表</button>
        </div>
        <div id="cc-warnings"></div>
        <div id="cc-result"></div>
      `;
      const apply = () => {
        renderResult(body, cache, {
          base: body.querySelector("#cc-base").value,
          cur: body.querySelector("#cc-cur").value,
          cat: body.querySelector("#cc-cat").value,
          type: body.querySelector("#cc-type").value,
        });
      };
      ["cc-base", "cc-cur", "cc-cat", "cc-type"].forEach((id) => {
        body.querySelector("#" + id).addEventListener("change", apply);
      });
      body.querySelector("#cc-reload").addEventListener("click", () => {
        cachePromise = null;
        render(body, cacheScope);
      });
      apply();
      W.initIcons(body);
      body.querySelector("#cc-hide-all").addEventListener("click", () => {
        const targets = Array.from(body.querySelectorAll('[data-collapse-target^="cp-"]'));
        setAllCollapsed(body, targets.some((el) => el.style.display !== "none"));
      });
    } catch (e) {
      body.innerHTML = `<div class="empty-state"><p>跨期对比加载失败: ${esc(e.message || e)}</p></div>`;
    }
  }

  function renderResult(body, cache, opts) {
    opts = { ...opts, metric: opts.metric || "avgPrice", trendRange: opts.trendRange || "8" };
    const cats = opts.cat === "全部" ? cache.cats : [opts.cat];
    const types = opts.type === "全部" ? ["BSR", "NEW"] : [opts.type];
    const warningsHtml = (cache.warnings || []).length
      ? `<div style="border:1px solid #fecaca;background:var(--down-weak);color:var(--down);border-radius:8px;padding:10px 12px;margin-bottom:12px">
          ${cache.warnings.map((w) => `<div style="font-size:13px">⚠ ${esc(w)}</div>`).join("")}
        </div>`
      : "";
    body.querySelector("#cc-warnings").innerHTML = warningsHtml;

    let html = `<h3 style="margin:14px 0 8px">双期指标对比 <span class="hint">${esc(opts.base)} → ${esc(opts.cur)}</span></h3>`;
    html += compareTableHtml(cache, opts);

    html += `<h3 style="margin:18px 0 8px">榜单异动</h3>`;
    html += `<p class="hint">本页判定口径：排名变化 ≥10 位且 ≥20%。注意「导出汇总 / 分析工具」用的是 &gt;20 位，两处口径不同，不要混用。</p>`;
    cats.forEach((cat) => types.forEach((type) => {
      const b = cache.byKey[`${opts.base}|${cat}|${type}`];
      const c = cache.byKey[`${opts.cur}|${cat}|${type}`];
      if (!b || !c) return;
      const moves = rankMoves(cache, opts.base, opts.cur, cat, type);
      html += `
        <div style="border:1px solid var(--line);border-radius:8px;padding:12px;background:var(--panel-2);margin-bottom:10px">
          <div style="font-weight:700">${esc(L(cat))} · ${type === "NEW" ? "新品榜" : "热卖榜"} <span class="tag">${esc(opts.base)} → ${esc(opts.cur)}</span></div>
          ${movesTable("新进 Top100", moves.newIn)}
          ${movesTable("跌出 Top100", moves.dropped)}
          ${movesTable("排名上升", moves.rises)}
          ${movesTable("排名下降", moves.drops)}
        </div>`;
    }));

    html += `<h3 style="margin:18px 0 8px">多期趋势</h3>`;
    html += trendChartsHtml(cache, opts);
    body.querySelector("#cc-result").innerHTML = html;
    W.initIcons(body);
    mountTrendChart(body, cache, opts);
    bindCollapse(body);
    setAllCollapsed(body, batchHidden);
    bindTrendControls(body, cache, opts);
  }

  window.CategoryCompare = { render };
})();
