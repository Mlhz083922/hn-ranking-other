(function () {
  "use strict";
  var V = "a40ce967dea9";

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
})();