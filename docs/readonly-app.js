(function () {
  "use strict";
  var V = "03f0e21f56a4";
  var PASSWORD_HASH = "c47ad772ab8141e427d2982db0fd7060cffad4806d218e87d3644fccaf07a461";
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
})();