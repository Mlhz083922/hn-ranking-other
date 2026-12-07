(function () {
  "use strict";
  var V = "4ef527b0a8fe";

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
    var m = url.match(/^\/api\/raw\?([^#]*)/);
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
})();