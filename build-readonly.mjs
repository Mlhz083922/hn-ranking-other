#!/usr/bin/env node
/**
 * 榜单分析 · 其他品类 —— 团队只读站构建脚本
 *
 * 参照 hn-search-terms-tracking-eu 的做法：
 *   本机工作台(8767) 的「榜单分析-其他」数据 → 打包为静态站 docs/ → GitHub Pages
 *
 * 数据源：/Users/yang/amazon-workbench/data/榜单Data/{Raw-其他,Output-其他}
 * 前端：  /Users/yang/amazon-workbench/app/public/{modules,vendor,styles.css}
 *
 * 只读站复用工作台原生的 category.js / category-compare.js / xlsx-reader.js，
 * 通过静态 API shim 把 /api/rankings、/api/reports、/api/raw 映射到打包好的数据文件，
 * 因此「子类目榜单 / 汇总报告 / 跨期对比」三个查看功能与本地完全一致；
 * 上传、新建品类、同步、分析工具等写操作在只读版被禁用。
 */
import { promises as fs } from "node:fs";
import path from "node:path";
import { createHash } from "node:crypto";
import { fileURLToPath } from "node:url";

const root = path.dirname(fileURLToPath(import.meta.url));
const workbenchDir = process.env.RANKING_WORKBENCH_DIR || "/Users/yang/amazon-workbench/app";
const rawDir = process.env.RANKING_OTHER_RAW_DIR || "/Users/yang/amazon-workbench/data/榜单Data/Raw-其他";
const outputDir = process.env.RANKING_OTHER_OUTPUT_DIR || "/Users/yang/amazon-workbench/data/榜单Data/Output-其他";
const siteDir = path.join(root, "docs");
const dataDir = path.join(siteDir, "data");
const rawOutDir = path.join(dataDir, "raw");
const reportsOutDir = path.join(dataDir, "reports");
const vendorDir = path.join(siteDir, "vendor");
const modulesDir = path.join(siteDir, "modules");

// SHA-256 of the read-only team password ("HN2026") — 与 US/EU 团队站一致
const READONLY_PASSWORD_HASH = "c47ad772ab8141e427d2982db0fd7060cffad4806d218e87d3644fccaf07a461";

function sha256(s) { return createHash("sha256").update(s).digest("hex"); }

async function exists(p) { try { await fs.access(p); return true; } catch { return false; } }

/** 精确字符串替换；找不到就报错，避免静默产出错误快照 */
function patch(source, needle, replacement, label) {
  if (!source.includes(needle)) throw new Error(`未匹配到替换点「${label}」，请核对工作台前端源码`);
  return source.replace(needle, replacement);
}

/** 删除两个标记之间的整段代码（含结束标记），用于移除只读版不需要的写操作 */
function patchBetween(source, startMarker, endMarker, replacement, label) {
  const start = source.indexOf(startMarker);
  if (start < 0) throw new Error(`未匹配到替换起点「${label}」，请核对工作台前端源码`);
  const end = source.indexOf(endMarker, start);
  if (end < 0) throw new Error(`未匹配到替换终点「${label}」，请核对工作台前端源码`);
  return source.slice(0, start) + replacement + source.slice(end + endMarker.length);
}

// ---------- 1. 准备目录 ----------
await fs.rm(siteDir, { recursive: true, force: true });
await fs.mkdir(rawOutDir, { recursive: true });
await fs.mkdir(reportsOutDir, { recursive: true });
await fs.mkdir(vendorDir, { recursive: true });
await fs.mkdir(modulesDir, { recursive: true });

// ---------- 2. 复制前端资源 ----------
const publicDir = path.join(workbenchDir, "public");
for (const name of ["category.js", "category-compare.js", "xlsx-reader.js", "xlsx-builder.js"]) {
  await fs.copyFile(path.join(publicDir, "modules", name), path.join(modulesDir, name));
}

// ---------- 2b. 只读站「刷新」按钮：仅重新读取静态数据源并重绘，不做任何写操作 ----------
// 工作台原按钮是「更新团队链接」（发布快照的写操作），只读站里必须换成纯读取刷新。
// 用 patch() 精确替换，工作台源码变动会立即报错，避免静默产出错误快照。
{
  const categoryPath = path.join(modulesDir, "category.js");
  let categoryJs = await fs.readFile(categoryPath, "utf8");
  categoryJs = patch(categoryJs,
    '<i data-lucide="Link2"></i><span>更新团队链接</span>',
    '<i data-lucide="Link2"></i><span>刷新</span>',
    "刷新按钮文案（初始渲染）");
  categoryJs = patch(categoryJs,
    'btn.innerHTML = `<i data-lucide="Loader" class="spin"></i><span>更新中…</span>`;',
    'btn.innerHTML = `<i data-lucide="Loader" class="spin"></i><span>刷新中…</span>`;',
    "刷新按钮文案（进行中）");
  categoryJs = patch(categoryJs,
    'btn.innerHTML = `<i data-lucide="Link2"></i><span>更新团队链接</span>`;',
    'btn.innerHTML = `<i data-lucide="Link2"></i><span>刷新</span>`;',
    "刷新按钮文案（恢复）");
  // 整段移除发布任务/轮询/结果弹窗等写操作，只读版只保留一次纯读取刷新
  categoryJs = patchBetween(categoryJs,
    '          const res = await W.api("/api/ranking-other/team-link/update", { method: "POST", body: "{}" });',
    '          modal.querySelector(\'[data-act="open"]\')?.addEventListener("click", () => window.open(link, "_blank", "noopener"));\n',
    '          await window.refreshReadOnlyData();\n',
    "刷新按钮只读逻辑");
  categoryJs = patch(categoryJs,
    '          W.toast("发布失败：" + (e.message || e), "error");',
    '          W.toast("刷新失败：" + (e.message || e), "error");',
    "刷新失败提示");
  await fs.writeFile(categoryPath, categoryJs, "utf8");
}
for (const name of ["lucide.min.js", "echarts.min.js", "jszip.min.js"]) {
  const src = path.join(publicDir, "vendor", name);
  if (await exists(src)) await fs.copyFile(src, path.join(vendorDir, name));
}
await fs.copyFile(path.join(publicDir, "site-config.js"), path.join(siteDir, "site-config.js"));
await fs.copyFile(path.join(publicDir, "favicon.png"), path.join(siteDir, "favicon.png")).catch(() => {});
await fs.copyFile(path.join(publicDir, "favicon.ico"), path.join(siteDir, "favicon.ico")).catch(() => {});

// 样式：工作台 styles.css 全量复制（包含榜单页所有样式）
let css = await fs.readFile(path.join(publicDir, "styles.css"), "utf8");

// ---------- 3. 打包榜单数据 ----------
// /api/rankings?scope=other 返回结构：{ categories: [{name, path, bsr:[file], new:[file], all:[file]}] }
// 文件对象含 name / rel / size / mtime_str 等，前端主要用 name。
async function describeFiles(absDir, relBase) {
  const out = [];
  if (!(await exists(absDir))) return out;
  for (const name of (await fs.readdir(absDir)).sort()) {
    if (name.startsWith(".")) continue;
    const abs = path.join(absDir, name);
    const st = await fs.stat(abs);
    if (!st.isFile()) continue;
    out.push({
      name,
      rel: relBase ? relBase + "/" + name : name,
      size: st.size,
      mtime: Math.floor(st.mtimeMs / 1000),
      mtime_str: new Date(st.mtimeMs).toLocaleString("zh-CN", { hour12: false }),
    });
  }
  return out;
}

const categories = [];
if (await exists(rawDir)) {
  for (const sub of (await fs.readdir(rawDir)).sort()) {
    const subPath = path.join(rawDir, sub);
    if (!(await fs.stat(subPath)).isDirectory()) continue;
    const files = await describeFiles(subPath, sub);
    const xlsx = files.filter((f) => /\.(xlsx|csv)$/i.test(f.name));
    categories.push({
      name: sub,
      path: subPath,
      bsr: xlsx.filter((f) => /^BSR/i.test(f.name)),
      new: xlsx.filter((f) => /^NEW/i.test(f.name)),
      all: xlsx,
    });
  }
}
// 与服务端一致的排序：未知品类按中文名排序
categories.sort((a, b) => a.name.localeCompare(b.name, "zh-CN"));

// 不再复制原始 xlsx：前端改用 prepare-data.mjs 生成的 JSON.gz（省 93% 体积）。
// 这里只统计数量用于 manifest。
let rawCount = 0;
for (const cat of categories) rawCount += cat.all.length;

// /api/reports?type=榜单-其他 返回 { type, dir, files:[...] }
const reportFiles = (await describeFiles(outputDir, "")).filter((f) => /\.(xlsx|csv)$/i.test(f.name));
const reportCount = reportFiles.length;

// 预解析所有 Excel → 紧凑 JSON.gz（去掉未使用的 base64 图片，体积省 ~93%）
// 用子进程调用，复用工作台的 playwright；前端 readFile 会直接读这些文件。
console.log("[build] 预解析 Excel 数据…");
{
  const { execFileSync } = await import("node:child_process");
  execFileSync(process.execPath, [path.join(root, "prepare-data.mjs")], {
    cwd: root,
    stdio: "inherit",
    env: { ...process.env },
  });
}

// 生成静态数据文件：结构与后端 API 返回一致
await fs.writeFile(path.join(dataDir, "rankings.json"), JSON.stringify({ categories }, null, 2), "utf8");
await fs.writeFile(path.join(dataDir, "reports.json"), JSON.stringify({ type: "榜单-其他", dir: "output", files: reportFiles }, null, 2), "utf8");

const assetVersion = sha256(new Date().toISOString() + rawCount + reportCount).slice(0, 12);
await fs.writeFile(path.join(dataDir, "version.json"), JSON.stringify({
  version: assetVersion,
  builtAt: new Date().toISOString(),
  categories: categories.length,
  rawFiles: rawCount,
  reportFiles: reportCount,
}, null, 2) + "\n", "utf8");

// ---------- 4. 只读版 CSS（密码门样式 + 隐藏写操作按钮） ----------
css += `
/* ===== 团队只读站附加样式 ===== */
.auth-gate {
  position: fixed; top: 0; right: 0; bottom: 0; left: 0; z-index: 2000;
  display: -webkit-flex; display: flex;
  -webkit-align-items: center; align-items: center;
  -webkit-justify-content: center; justify-content: center;
  overflow-y: auto; padding: 20px 0;
  background: var(--bg, #0b1220);
}
.app-shell[hidden] { display: none !important; }
.auth-box {
  width: min(400px, 92vw); padding: 30px 24px; margin: auto;
  background: var(--panel, #151b2b); border: 1px solid var(--line, #263041);
  border-radius: 14px; box-shadow: 0 16px 40px rgba(0,0,0,.35); text-align: center;
}
.auth-logo {
  width: 48px; height: 48px; margin: 0 auto 14px; display: flex;
  align-items: center; justify-content: center;
  background: var(--accent, #4f8cff); color: #fff; border-radius: 12px;
  font-weight: 700; font-size: 22px;
}
.auth-box h1 { font-size: 20px; margin: 0 0 8px; }
.auth-box p { color: var(--muted, #8b97ad); margin: 0 0 18px; font-size: 14px; }
.auth-box input {
  width: 100%; box-sizing: border-box; margin-bottom: 12px; padding: 10px 12px;
  border: 1px solid var(--line-strong, #364155); border-radius: 8px;
  background: var(--panel-2, #1b2233); color: var(--ink, #e6eaf2); font-size: 14px;
}
.auth-box .btn { width: 100%; }
.auth-error { color: #ef6b73; margin: 10px 0 0; font-size: 13px; }
.readonly-badge {
  display: inline-flex; align-items: center; gap: 6px;
  padding: 4px 10px; border-radius: 999px; font-size: 12px;
  background: rgba(79,140,255,.12); color: var(--accent, #4f8cff);
  border: 1px solid rgba(79,140,255,.3);
}
/* 只读版隐藏所有写操作入口 */
.btn-cat-add, #btn-cat-add, #btn-cat-add-empty,
#btn-cat-upload, #btn-cat-upload-empty, #rk-upload-input,
#btn-auto-report-top, #btn-rank-sync,
button[data-mode="tool"],
#btn-export, [data-action="export"],
button[id*="enrich"], button[id*="fix-parent"] { display: none !important; }
`;
await fs.writeFile(path.join(siteDir, "styles.css"), css, "utf8");

// ---------- 5. 只读版 index.html ----------
const html = `<!doctype html>
<html lang="zh-CN">
  <head>
    <meta charset="utf-8" />
    <meta name="viewport" content="width=device-width, initial-scale=1" />
    <title>榜单分析 · 其他品类（团队只读站）</title>
    <link rel="icon" href="favicon.png" type="image/png" />
    <link rel="stylesheet" href="styles.css?v=${assetVersion}" />
  </head>
  <body>
    <div id="auth-gate" class="auth-gate">
      <form id="auth-form" class="auth-box">
        <div class="auth-logo">榜</div>
        <h1>榜单分析 · 其他品类</h1>
        <p>团队只读站 · 输入访问密码查看 · 24 小时内免重复验证</p>
        <input id="auth-pass" type="password" placeholder="访问密码" autocomplete="current-password" />
        <button class="btn btn-primary" type="submit">进入</button>
        <p id="auth-error" class="auth-error" hidden>密码错误，请重试</p>
      </form>
    </div>
    <div class="app-shell" id="app-shell" hidden>
      <aside class="sidebar" id="sidebar">
        <div class="brand">
          <span class="brand-mark"><img src="favicon.png" alt="" /></span>
          <div class="brand-text">
            <strong>榜单分析<br />其他品类</strong>
            <small>Ranking Analysis<br />Read-only</small>
          </div>
        </div>
        <nav class="side-nav" aria-label="主导航">
          <button class="nav-group" data-group="ranking">
            <i data-lucide="BarChart3"></i>
            <span class="nav-group-label">市场调研</span>
            <i data-lucide="ChevronDown" class="nav-group-caret"></i>
          </button>
          <div class="nav-group-items" data-group-items="ranking">
            <button class="nav-item is-active" data-view="category-other">
              <i data-lucide="Layers"></i><span>榜单分析-其他</span>
            </button>
          </div>
        </nav>
        <div style="padding:14px 16px;border-top:1px solid var(--line);margin-top:auto">
          <span class="readonly-badge"><i data-lucide="Lock"></i>团队只读 · 数据截至 <span id="built-at"></span></span>
        </div>
      </aside>
      <main class="main" id="main"><div id="view-root"></div></main>
    </div>
    <div id="toast-root"></div>
    <script src="site-config.js"></script>
    <script src="vendor/lucide.min.js?v=${assetVersion}"></script>
    <script src="vendor/jszip.min.js?v=${assetVersion}"></script>
    <script async src="vendor/echarts.min.js?v=${assetVersion}"></script>
    <script src="workbench-shim.js?v=${assetVersion}"></script>
    <script src="modules/xlsx-reader.js?v=${assetVersion}"></script>
    <script src="modules/xlsx-builder.js?v=${assetVersion}"></script>
    <script src="modules/category-compare.js?v=${assetVersion}"></script>
    <script src="modules/category.js?v=${assetVersion}"></script>
    <script src="readonly-app.js?v=${assetVersion}"></script>
  </body>
</html>`;
await fs.writeFile(path.join(siteDir, "index.html"), html, "utf8");

// ---------- 6a. Workbench shim（必须在 category.js 之前加载） ----------
const shimJs = `(function () {
  "use strict";
  var V = "${assetVersion}";

  // 点「刷新」时由 readonly-app.js 设置时间戳，绕过 Pages 的 10 分钟静态缓存，
  // 确保读到的是数据源当前最新版本（只读取，不写入）。
  function withCb(url) {
    var cb = window.__roCacheBust;
    return cb ? url + (url.indexOf("?") >= 0 ? "&" : "?") + "cb=" + cb : url;
  }

  function $(s) { return document.querySelector(s); }
  function $$(s) { return Array.from(document.querySelectorAll(s)); }
  function esc(s) {
    return String(s == null ? "" : s)
      .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  }
  function fmtSize(bytes) {
    if (bytes == null) return "-";
    if (bytes < 1024) return bytes + " B";
    if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(1) + " KB";
    return (bytes / 1024 / 1024).toFixed(2) + " MB";
  }
  function fmtNum(n, d) {
    if (n == null || isNaN(n)) return "-";
    return Number(n).toLocaleString("zh-CN", { maximumFractionDigits: d == null ? 2 : d });
  }
  function initIcons(root) {
    if (window.lucide) lucide.createIcons({ root: root || document });
  }
  function toast(msg, type) {
    var root = $("#toast-root");
    if (!root) return;
    var el = document.createElement("div");
    el.className = "toast" + (type ? " " + type : "");
    el.innerHTML = '<i data-lucide="info"></i><span>' + esc(msg) + "</span>";
    root.appendChild(el);
    initIcons(el);
    setTimeout(function () { el.remove(); }, 3200);
  }

  // ---------- 静态 API shim：把后端请求映射到打包数据 ----------
  async function api(path, options) {
    var method = String((options && options.method) || "GET").toUpperCase();
    if (method !== "GET") throw new Error("只读版本：此操作已禁用，仅提供查看");
    if (path.indexOf("/api/rankings?") === 0 || path === "/api/rankings") {
      return fetch(withCb("./data/rankings.json?v=" + V)).then(function (r) { return r.json(); });
    }
    if (path.indexOf("/api/reports?") === 0 || path === "/api/reports") {
      return fetch(withCb("./data/reports.json?v=" + V)).then(function (r) { return r.json(); });
    }
    throw new Error("只读版本：不支持的请求 " + path);
  }

  // 覆盖原生 fetch，把 /api/raw 映射到静态文件
  var nativeFetch = window.fetch.bind(window);
  window.fetch = function (input, init) {
    var url = typeof input === "string" ? input : (input && input.url) || String(input);
    var m = url.match(/^\\/api\\/raw\\?([^#]*)/);
    if (m) {
      var q = new URLSearchParams(m[1]);
      var fileParam = q.get("file") || "";
      var dirKey = q.get("dir") || "output";
      var parts = fileParam.split("/");
      var prefixed = parts[0] === "榜单-其他";
      var rest = prefixed ? parts.slice(1).join("/") : fileParam;
      // 汇总报告：dir=output（或无 dir）且文件名形如 榜单分析汇总_*.xlsx → reports
      // 榜单原始文件：dir=raw → raw
      // 映射到预解析的 JSON.gz（体积省 93%），由覆盖后的 XlsxReader.readFile 消费
      var isReport = dirKey !== "raw" && /^榜单分析汇总_/.test(rest);
      var sub = isReport ? "reports/" : "raw/";
      return nativeFetch(withCb("./data/parsed/" + sub + encodeURI(rest) + ".json.gz?v=" + V), init);
    }
    if (url.indexOf("./data/") === 0 || url.indexOf("data/") === 0) return nativeFetch(input, init);
    if (url.charAt(0) === "/") throw new Error("只读版本：不支持的请求 " + url);
    return nativeFetch(input, init);
  };

  // ---------- 同步 SHA-256（不依赖 crypto.subtle，兼容所有 Safari） ----------
  function sha256Sync(msg) {
    function rr(n, s) { return (n << s) | (n >>> (32 - s)); }
    function rotr(n, s) { return (n >>> s) | (n << (32 - s)); }
    var K = [
      0x428a2f98,0x71374491,0xb5c0fbcf,0xe9b5dba5,0x3956c25b,0x59f111f1,0x923f82a4,0xab1c5ed5,
      0xd807aa98,0x12835b01,0x243185be,0x550c7dc3,0x72be5d74,0x80deb1fe,0x9bdc06a7,0xc19bf174,
      0xe49b69c1,0xefbe4786,0x0fc19dc6,0x240ca1cc,0x2de92c6f,0x4a7484aa,0x5cb0a9dc,0x76f988da,
      0x983e5152,0xa831c66d,0xb00327c8,0xbf597fc7,0xc6e00bf3,0xd5a79147,0x06ca6351,0x14292967,
      0x27b70a85,0x2e1b2138,0x4d2c6dfc,0x53380d13,0x650a7354,0x766a0abb,0x81c2c92e,0x92722c85,
      0xa2bfe8a1,0xa81a664b,0xc24b8b70,0xc76c51a3,0xd192e819,0xd6990624,0xf40e3585,0x106aa070,
      0x19a4c116,0x1e376c08,0x2748774c,0x34b0bcb5,0x391c0cb3,0x4ed8aa4a,0x5b9cca4f,0x682e6ff3,
      0x748f82ee,0x78a5636f,0x84c87814,0x8cc70208,0x90befffa,0xa4506ceb,0xbef9a3f7,0xc67178f2
    ];
    var h = [0x6a09e667,0xbb67ae85,0x3c6ef372,0xa54ff53a,0x510e527f,0x9b05688c,0x1f83d9ab,0x5be0cd19];
    var bytes = new TextEncoder().encode(msg);
    var bitLen = bytes.length * 8;
    var withOne = bytes.length + 1;
    var paddedLen = Math.ceil((withOne + 8) / 64) * 64;
    var data = new Uint8Array(paddedLen);
    data.set(bytes);
    data[bytes.length] = 0x80;
    var dv = new DataView(data.buffer);
    dv.setUint32(paddedLen - 4, bitLen >>> 0, false);
    dv.setUint32(paddedLen - 8, Math.floor(bitLen / 4294967296), false);
    var w = new Array(64);
    for (var i = 0; i < paddedLen; i += 64) {
      for (var t = 0; t < 16; t++) w[t] = dv.getUint32(i + t * 4, false);
      for (var t2 = 16; t2 < 64; t2++) {
        var s0 = rotr(w[t2-15],7) ^ rotr(w[t2-15],18) ^ (w[t2-15] >>> 3);
        var s1 = rotr(w[t2-2],17) ^ rotr(w[t2-2],19) ^ (w[t2-2] >>> 10);
        w[t2] = (w[t2-16] + s0 + w[t2-7] + s1) | 0;
      }
      var a=h[0],b=h[1],c=h[2],d=h[3],e=h[4],f=h[5],g=h[6],hh=h[7];
      for (var j = 0; j < 64; j++) {
        var S1 = rotr(e,6) ^ rotr(e,11) ^ rotr(e,25);
        var ch = (e & f) ^ (~e & g);
        var t1 = (hh + S1 + ch + K[j] + w[j]) | 0;
        var S0 = rotr(a,2) ^ rotr(a,13) ^ rotr(a,22);
        var maj = (a & b) ^ (a & c) ^ (b & c);
        var t2b = (S0 + maj) | 0;
        hh=g; g=f; f=e; e=(d + t1)|0; d=c; c=b; b=a; a=(t1 + t2b)|0;
      }
      h[0]=(h[0]+a)|0; h[1]=(h[1]+b)|0; h[2]=(h[2]+c)|0; h[3]=(h[3]+d)|0;
      h[4]=(h[4]+e)|0; h[5]=(h[5]+f)|0; h[6]=(h[6]+g)|0; h[7]=(h[7]+hh)|0;
    }
    return h.map(function (n) {
      var s = (n >>> 0).toString(16);
      while (s.length < 8) s = "0" + s;
      return s;
    }).join("");
  }

  // ---------- Workbench shim ----------
  var views = {};
  window.Workbench = {
    $: $, $$: $$, esc: esc, fmtSize: fmtSize, fmtNum: fmtNum, toast: toast,
    api: api, initIcons: initIcons, views: views, fetch: window.fetch,
    byId: function (id) { return document.getElementById(id); },
    sha256: sha256Sync,
    sites: window.WorkbenchSites,
    switchView: function () {},
    ensureModules: function () { return Promise.resolve(); },
  };
})();`;
await fs.writeFile(path.join(siteDir, "workbench-shim.js"), shimJs, "utf8");

// ---------- 6b. 只读版 app.js（密码门 + 渲染） ----------
const appJs = `(function () {
  "use strict";
  var V = "${assetVersion}";
  var PASSWORD_HASH = "${READONLY_PASSWORD_HASH}";
  var AUTH_KEY = "hnRankingOtherAuth";
  var W = window.Workbench;
  var esc = W.esc;
  var $ = W.$;

  // ---------- 覆盖 XlsxReader.readFile：直接读预解析的 JSON.gz ----------
  // fetch 已被 shim 重定向到 parsed/*.json.gz，这里检测 gzip 魔数并解压。
  // 若传入的是原始 xlsx（未预解析，兜底），回退到原实现。
  (function () {
    var XR = window.XlsxReader;
    if (!XR) return;
    var original = XR.readFile.bind(XR);
    XR.readFile = async function (input) {
      var buf = input && input.arrayBuffer;
      if (!(buf instanceof ArrayBuffer) || buf.byteLength < 2) return original(input);
      var head = new Uint8Array(buf, 0, 2);
      if (head[0] !== 0x1f || head[1] !== 0x8b) return original(input); // 原始 xlsx，走原解析
      try {
        var text = "";
        if (typeof DecompressionStream === "function") {
          try {
            var ds = new DecompressionStream("gzip");
            var stream = new Blob([buf]).stream().pipeThrough(ds);
            text = await new Response(stream).text();
          } catch (e1) { text = ""; }
        }
        if (!text) {
          // Safari 旧版无 DecompressionStream，用已加载的 JSZip.ungzip 兜底
          if (window.JSZip && typeof window.JSZip.ungzip === "function") {
            var out = await window.JSZip.ungzip(buf);
            text = typeof out === "string" ? out : new TextDecoder().decode(out);
          }
        }
        if (text) return JSON.parse(text); // {name, size, sheets:[{name, rows}]}
        return original(input);
      } catch (e) {
        return original(input);
      }
    };
  })();

  // ---------- 密码门（同步校验，兼容 Safari） ----------
  function authValid() {
    try {
      var until = Number(localStorage.getItem(AUTH_KEY) || 0);
      return until > Date.now();
    } catch (e) { return false; }
  }
  function showApp() {
    $("#auth-gate").style.display = "none";
    $("#app-shell").hidden = false;
    W.initIcons();
    // 渲染榜单分析-其他
    try {
      window.CategoryView.render($("#view-root"), { scope: "other" });
    } catch (e) {
      $("#view-root").innerHTML = '<div class="empty-state"><p>加载失败：' + esc(e.message) + "</p></div>";
    }
  }

  // ---------- 「刷新」：只重新读取打包好的静态数据源并重绘，不写入/不发布 ----------
  // 与热搜词团队站的「刷新」一致：重新拉取数据源最新快照，更新构建日期，保留当前 tab。
  window.refreshReadOnlyData = async function () {
    var cb = String(Date.now());
    window.__roCacheBust = cb; // shim 的 withCb() 会给所有数据请求附加该时间戳
    try {
      var v = await fetch("./data/version.json?v=" + V + "&cb=" + cb).then(function (r) { return r.json(); });
      var built = $("#built-at");
      if (built) built.textContent = (v.builtAt || "").slice(0, 10);
      // 通过 shim 重新读取索引（带 cb 绕过缓存），随后重绘当前视图
      await W.api("/api/rankings");
      await W.api("/api/reports");
      var root = $("#view-root");
      var cv = window.CategoryView;
      if (!cv || !root) throw new Error("视图尚未就绪");
      var mode = cv.mode || "viewer";
      cv.render(root, { scope: "other" });
      var tab = root.querySelector('.seg-tabs button[data-mode="' + mode + '"]');
      if (tab) tab.click();
      W.toast("已刷新", "success");
      return true;
    } catch (e) {
      W.toast("刷新失败：" + (e && e.message ? e.message : e), "error");
      return false;
    }
  };

  $("#auth-form").addEventListener("submit", function (e) {
    e.preventDefault();
    var pass = $("#auth-pass").value || "";
    var btn = $("#auth-form button[type=submit]");
    var errEl = $("#auth-error");
    errEl.hidden = true;
    if (btn) { btn.disabled = true; btn.textContent = "验证中…"; }
    // 让浏览器有机会重绘出「验证中…」再计算
    setTimeout(function () {
      try {
        var hash = W.sha256(pass);
        if (hash !== PASSWORD_HASH) {
          errEl.hidden = false;
          if (btn) { btn.disabled = false; btn.textContent = "进入"; }
          return;
        }
        try { localStorage.setItem(AUTH_KEY, String(Date.now() + 24 * 3600 * 1000)); } catch (e2) {}
        showApp();
      } catch (e3) {
        errEl.textContent = "验证失败：" + (e3.message || e3);
        errEl.hidden = false;
        if (btn) { btn.disabled = false; btn.textContent = "进入"; }
      }
    }, 50);
  });
  if (authValid()) showApp();

  // 构建时间
  fetch("./data/version.json?v=" + V).then(function (r) { return r.json(); }).then(function (v) {
    var el = $("#built-at");
    if (el) el.textContent = (v.builtAt || "").slice(0, 10);
  }).catch(function () {});
})();`;
await fs.writeFile(path.join(siteDir, "readonly-app.js"), appJs, "utf8");

// ---------- 7. README ----------
const readme = `# 榜单分析 · 其他品类（团队只读站）

把 \`docs/\` 目录发布到 GitHub Pages，供团队只读查看「榜单分析-其他」的周度榜单（BSR / NEW Top100）与汇总分析报告。

- 数据源：本机亚马逊运营工作台（8767）的「榜单分析-其他」
  - \`/Users/yang/amazon-workbench/data/榜单Data/Raw-其他\`
  - \`/Users/yang/amazon-workbench/data/榜单Data/Output-其他\`
- 只读站网址：https://mlhz083922.github.io/hn-ranking-other/
- 访问密码：\`HN2026\`（与 US / EU 团队站一致，24 小时内免重复验证）

## 首次启用（一次性）

1. 仓库 Settings → Pages，Source 选 **Deploy from a branch**，分支 \`main\`，目录 \`/docs\`。
2. 推送凭据：把 GitHub Token 写入 \`~/.config/hn-ranking-other/github-credentials\`：

   \`\`\`
   https://Mlhz083922:<你的TOKEN>@github.com
   \`\`\`

## 更新数据快照

工作台「榜单分析-其他」页顶部「更新团队链接」按钮会一键完成：构建 → 提交 → 推送。手动执行：

\`\`\`bash
node build-readonly.mjs
git add -A
git commit -m "update ranking read-only snapshot"
git push origin main
\`\`\`

GitHub Pages 自动重建，1-3 分钟后网址不变即可见最新数据。

## 说明

- 只读版复用工作台原生前端，保留「子类目榜单 / 汇总报告 / 跨期对比」三个查看功能。
- 页面顶部「刷新」按钮只重新读取已打包的静态数据源并更新视图，**不会修改数据源内容、也不会发布**；要更新站点数据需在工作台执行构建/推送。
- 上传、新建品类、同步、分析工具、导出等写操作在只读版被禁用。
- 数据在公开仓库中，请勿放置未公开的敏感经营数据。
`;
await fs.writeFile(path.join(root, "README.md"), readme, "utf8");

await fs.writeFile(path.join(root, ".gitignore"), "node_modules/\n", "utf8");

console.log(`[build] 完成：${categories.length} 个品类，${rawCount} 个榜单文件，${reportCount} 份报告`);
console.log(`[build] 静态站目录：${siteDir}`);
