(function () {
  "use strict";
  var V = "4869d6db9807";
  var PASSWORD_HASH = "c47ad772ab8141e427d2982db0fd7060cffad4806d218e87d3644fccaf07a461";
  var AUTH_KEY = "hnRankingOtherAuth";
  var W = window.Workbench;
  var esc = W.esc;
  var $ = W.$;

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