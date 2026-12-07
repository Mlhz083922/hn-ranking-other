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

// 复制 Raw 文件到 docs/data/raw/<品类>/<文件>
let rawCount = 0;
for (const cat of categories) {
  const srcDir = path.join(rawDir, cat.name);
  const dstDir = path.join(rawOutDir, cat.name);
  await fs.mkdir(dstDir, { recursive: true });
  for (const f of cat.all) {
    await fs.copyFile(path.join(srcDir, f.name), path.join(dstDir, f.name));
    rawCount++;
  }
}

// /api/reports?type=榜单-其他 返回 { type, dir, files:[...] }
const reportFiles = (await describeFiles(outputDir, "")).filter((f) => /\.(xlsx|csv)$/i.test(f.name));
let reportCount = 0;
for (const f of reportFiles) {
  await fs.copyFile(path.join(outputDir, f.name), path.join(reportsOutDir, f.name));
  reportCount++;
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
  position: fixed; inset: 0; z-index: 2000;
  display: flex; align-items: center; justify-content: center;
  background: var(--bg, #0b1220);
}
.auth-box {
  width: min(400px, 92vw); padding: 30px;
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
    <script src="vendor/echarts.min.js?v=${assetVersion}"></script>
    <script src="vendor/jszip.min.js?v=${assetVersion}"></script>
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
      return fetch("./data/rankings.json?v=" + V).then(function (r) { return r.json(); });
    }
    if (path.indexOf("/api/reports?") === 0 || path === "/api/reports") {
      return fetch("./data/reports.json?v=" + V).then(function (r) { return r.json(); });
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
      var isReport = dirKey !== "raw" && /^榜单分析汇总_/.test(rest);
      var base = isReport ? "./data/reports/" : "./data/raw/";
      return nativeFetch(base + encodeURI(rest) + "?v=" + V, init);
    }
    if (url.indexOf("./data/") === 0 || url.indexOf("data/") === 0) return nativeFetch(input, init);
    if (url.charAt(0) === "/") throw new Error("只读版本：不支持的请求 " + url);
    return nativeFetch(input, init);
  };

  // ---------- Workbench shim ----------
  var views = {};
  window.Workbench = {
    $: $, $$: $$, esc: esc, fmtSize: fmtSize, fmtNum: fmtNum, toast: toast,
    api: api, initIcons: initIcons, views: views, fetch: window.fetch,
    byId: function (id) { return document.getElementById(id); },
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

  // ---------- 密码门 ----------
  function sha256(text) {
    var bytes = new TextEncoder().encode(text);
    return crypto.subtle.digest("SHA-256", bytes).then(function (buf) {
      return Array.from(new Uint8Array(buf)).map(function (b) {
        return b.toString(16).padStart(2, "0");
      }).join("");
    });
  }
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
  $("#auth-form").addEventListener("submit", function (e) {
    e.preventDefault();
    var pass = $("#auth-pass").value || "";
    sha256(pass).then(function (hash) {
      if (hash !== PASSWORD_HASH) {
        $("#auth-error").hidden = false;
        return;
      }
      try { localStorage.setItem(AUTH_KEY, String(Date.now() + 24 * 3600 * 1000)); } catch (e) {}
      showApp();
    });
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
- 上传、新建品类、同步、分析工具、导出等写操作在只读版被禁用。
- 数据在公开仓库中，请勿放置未公开的敏感经营数据。
`;
await fs.writeFile(path.join(root, "README.md"), readme, "utf8");

await fs.writeFile(path.join(root, ".gitignore"), "node_modules/\n", "utf8");

console.log(`[build] 完成：${categories.length} 个品类，${rawCount} 个榜单文件，${reportCount} 份报告`);
console.log(`[build] 静态站目录：${siteDir}`);
