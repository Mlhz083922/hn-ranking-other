/* ============================================================
   模块一 · 榜单分析
   1) 子类目榜单：按 比基尼/连体/坦基尼套装/坦基尼上衣 拆分，
      分别查看 BSR 热卖榜 / NEW 新品榜 Top100 产品
   2) 报告查看器：读取 榜单Data/Output/*.xlsx（汇总+4子类目）
   3) 分析工具：上传卖家精灵 TOP100 xlsx，前端重写核心统计
      （市场格局 / 定价策略 / 评价健康度 / 榜位异动）
   ============================================================ */

(function () {
  "use strict";

  const W = window.Workbench;
  const XR = window.XlsxReader;
  const esc = W.esc, fmtNum = W.fmtNum;

  // 榜单列中文映射（卖家精灵导出格式）
  const RANK_COLS = {
    rank: /^#|排名/,
    asin: /^asin$/i,
    brand: /^品牌$/,
    title: /^商品标题$/,
    price: /^价格/,
    prime: /^Prime价格/,
    coupon: /^Coupon$/,
    reviews: /^评分数$/,
    newReviews: /^月新增评分数$/,
    rating: /^评分$/,
    bsrBig: /^大类BSR$/,
    bsrSmall: /^小类BSR$/,
    monthSales: /^月销量$/,
    salesGrowth: /^月销量增长率$/,
    monthRevenue: /^月销售额/,
    variants: /^变体数$/,
    days: /^上架天数$/,
    listed: /^上架时间$/,
    fba: /^FBA/,
    margin: /^毛利率/,
    image: /^商品主图$/,
  };
  const RANK_PAGE_SIZE = 50;
  const MIN_ANALYSIS_PRODUCTS = 40;

  /* 「榜单分析-其他」的目录名是中文，界面统一展示文件名里的英文品类名：
     BSR(Casual(Current))-100-US-20261110.xlsx → Casual
     目录名（c.name）仍作为数据读取路径和内部 key，不能替换。 */
  const OTHER_CAT_LABELS = {};
  function catLabelFromFiles(c) {
    const files = (c && c.all) || [];
    const f = files.find((x) => /^BSR/i.test(x.name)) || files[0];
    const m = f && f.name.match(/^(?:BSR|NEW)\(([^()]+)\(/i);
    return m ? m[1].trim() : c.name;
  }
  async function fetchRankingCats(scope) {
    const data = await W.api("/api/rankings" + (scope === "other" ? "?scope=other" : ""));
    const cats = data.categories || [];
    if (scope === "other") {
      cats.forEach((c) => { OTHER_CAT_LABELS[c.name] = catLabelFromFiles(c); });
    }
    return cats;
  }
  function displayCat(name, scope) {
    return scope === "other" && OTHER_CAT_LABELS[name] ? OTHER_CAT_LABELS[name] : name;
  }
  window.CategoryFetchCats = fetchRankingCats;
  window.CategoryDisplayName = displayCat;

  const view = {
    mode: "viewer", // viewer | tool
    scope: null, // null=主榜单（榜单Data/Raw）| "other"=其他品类（榜单Data/Raw-其他，手动上传）
    displayCat(name) { return displayCat(name, this.scope); },
    reports: [],
    selectedReport: null,
    parsed: null,
    toolData: null,

    render(root, opts) {
      this.scope = opts && opts.scope === "other" ? "other" : null;
      const isOther = this.scope === "other";
      root.innerHTML = `
        <div class="page-head">
          <div>
            <h1>${isOther ? "榜单分析 · 其他品类" : "榜单分析"}</h1>
            <p>${isOther
              ? "其他品类的周度榜单分析（BSR / NEW Top100）。数据空间独立（榜单Data/Raw-其他），通过「上传榜单」手动导入，分析流程与主榜单完全一致。"
              : "Amazon Swimwear 周度榜单分析（BSR Top100 + New Releases Top100，四个子类目）。按类目分析SOP 5维度框架执行：市场格局、产品卖点、设计趋势、定价策略、评价增长。"}</p>
          </div>
          <div class="head-actions">
            <div class="seg-tabs">
              <button data-mode="rankings" data-lucide-icon="ListOrdered">
                <i data-lucide="ListOrdered"></i>子类目榜单
              </button>
              <button class="is-active" data-mode="viewer" data-lucide-icon="FolderKanban">
                <i data-lucide="FolderKanban"></i>汇总报告
              </button>
              <button data-mode="compare" data-lucide-icon="GitCompare">
                <i data-lucide="GitCompare"></i>跨期对比
              </button>
              <button data-mode="tool" data-lucide-icon="Wand2">
                <i data-lucide="Wand2"></i>分析工具
              </button>
            </div>
            ${isOther
              ? `<button class="btn" id="btn-ranking-other-team-link" title="生成榜单只读快照并发布到团队链接（GitHub Pages），同步后对方即可看到最新数据">
              <i data-lucide="Link2"></i><span>刷新</span>
            </button>`
              : `<button class="btn btn-primary" id="btn-rank-sync" title="从榜单分析库（hn-ranking-analysis）同步每周榜单数据：四个品类 × BSR/NEW，已有数据期自动跳过">
              <i data-lucide="CloudDownload"></i><span>一键同步榜单数据</span>
            </button>`}
          </div>
        </div>
        <div id="category-body"></div>
      `;

      root.querySelectorAll(".seg-tabs button").forEach((b) => {
        b.addEventListener("click", () => {
          root.querySelectorAll(".seg-tabs button").forEach((x) => x.classList.remove("is-active"));
          b.classList.add("is-active");
          this.mode = b.dataset.mode;
          W.initIcons(root);
          if (this.mode === "compare") {
            if (window.CategoryCompare) {
              window.CategoryCompare.render(root.querySelector("#category-body"), this.scope);
            } else {
              root.querySelector("#category-body").innerHTML = `<div class="empty-state"><p>跨期对比模块加载失败</p></div>`;
            }
          } else {
            this[this.mode === "viewer" ? "renderViewer" : this.mode === "tool" ? "renderTool" : "renderRankings"](root);
          }
        });
      });
      /* 「榜单分析-其他」团队只读站：一键生成快照并发布（GitHub Pages） */
      const teamLinkBtn = root.querySelector("#btn-ranking-other-team-link");
      if (teamLinkBtn) teamLinkBtn.addEventListener("click", async () => {
        const btn = teamLinkBtn;
        btn.disabled = true;
        btn.innerHTML = `<i data-lucide="Loader" class="spin"></i><span>刷新中…</span>`;
        W.initIcons(btn);
        try {
          if (typeof window.refreshReadOnlyData === "function") {
            await window.refreshReadOnlyData();
            return;
          }
          const res = await W.api("/api/ranking-other/team-link/update", { method: "POST", body: "{}" });
          const jobId = res.jobId;
          if (!jobId && !(res.job && res.job.ok)) throw new Error(res.error || "无法创建更新任务");
          let job = res.job || null;
          // 轮询任务状态
          if (jobId) {
            for (let i = 0; i < 120; i++) {
              const s = await W.api("/api/ranking-other/team-link/status");
              job = s && s.job;
              if (job && job.done) break;
              await new Promise((r) => setTimeout(r, 1500));
            }
          }
          if (job && job.done && !job.ok) throw new Error(job.error || "发布失败");
          const link = "https://mlhz083922.github.io/hn-ranking-other/";
          const changed = job && job.changed;
          W.toast(changed ? "团队链接已更新，约 1-3 分钟后可见" : "数据已是最新，无需更新", "success");
          // 结果弹窗：显示链接、日志、复制/打开
          const modal = document.createElement("div");
          modal.className = "modal-mask";
          modal.innerHTML = `
            <div class="modal" style="max-width:560px">
              <div class="modal-head">
                <h3>团队链接 · 榜单分析-其他</h3>
                <button class="modal-close" data-close title="关闭">&times;</button>
              </div>
              <div class="modal-body">
                <p style="color:var(--muted);margin:0 0 12px">${W.esc(job?.message || "同步完成")}</p>
                <p><a href="${link}" target="_blank" rel="noopener">${link}</a></p>
                <p class="hint" style="color:var(--muted);font-size:12px">访问密码：HN2026（与热搜词团队站一致）</p>
                ${job && job.log && job.log.length ? `<details style="margin-top:14px">
                  <summary style="cursor:pointer;font-size:13px;color:var(--muted)">查看更新日志</summary>
                  <pre style="white-space:pre-wrap;word-break:break-all;font-size:11px;line-height:1.5;max-height:280px;overflow:auto;background:var(--panel-2);padding:10px;border-radius:6px;margin-top:8px">${W.esc(job.log.join("\n\n"))}</pre>
                </details>` : ""}
              </div>
              <div style="display:flex;gap:8px;justify-content:flex-end;padding:14px 20px;border-top:1px solid var(--line)">
                <button class="btn" data-act="copy"><i data-lucide="Copy"></i>复制链接</button>
                <button class="btn btn-primary" data-act="open"><i data-lucide="ExternalLink"></i>打开链接</button>
                <button class="btn" data-close>关闭</button>
              </div>
            </div>`;
          document.body.appendChild(modal);
          W.initIcons(modal);
          const close = () => modal.remove();
          modal.querySelectorAll("[data-close]").forEach((el) => el.addEventListener("click", close));
          modal.addEventListener("click", (e) => { if (e.target === modal) close(); });
          modal.querySelector('[data-act="copy"]')?.addEventListener("click", () => {
            if (navigator.clipboard?.writeText) {
              navigator.clipboard.writeText(link).then(() => W.toast("链接已复制", "success"));
            } else {
              W.toast("当前浏览器不支持自动复制，请手动复制", "error");
            }
          });
          modal.querySelector('[data-act="open"]')?.addEventListener("click", () => window.open(link, "_blank", "noopener"));
        } catch (e) {
          W.toast("发布失败：" + (e.message || e), "error");
        } finally {
          btn.disabled = false;
          btn.innerHTML = `<i data-lucide="Link2"></i><span>刷新</span>`;
          W.initIcons(btn);
        }
      });

      const syncBtn = root.querySelector("#btn-rank-sync");
      if (syncBtn) syncBtn.addEventListener("click", async () => {
        const btn = syncBtn;
        btn.disabled = true;
        btn.innerHTML = `<i data-lucide="Loader" class="spin"></i><span>同步中…</span>`;
        W.initIcons(btn);
        try {
          const res = await W.api("/api/rankings/sync-site", { method: "POST", body: "{}" });
          if (res.added > 0 || res.repaired > 0) {
            const parts = [];
            if (res.added) parts.push(`新增 ${res.added} 个榜单文件`);
            if (res.repaired) parts.push(`补全 ${res.repaired} 个旧文件（补入父ASIN列）`);
            W.toast(`同步完成：${parts.join("，")}，最新期 ${res.latestDate || ""}`, "success");
            if (this.mode === "rankings") this.renderRankings(root);
          } else {
            W.toast(`已是最新数据（最新期 ${res.latestDate || ""}），无新增`, "ok");
          }
        } catch (e) {
          W.toast("同步失败: " + (e.message || e), "error");
        } finally {
          btn.disabled = false;
          btn.innerHTML = `<i data-lucide="CloudDownload"></i><span>一键同步榜单数据</span>`;
          W.initIcons(btn);
        }
      });

      this.renderViewer(root);
    },

    /* ========== 子类目榜单 ========== */
    async renderRankings(root) {
      const body = root.querySelector("#category-body");
      const isOther = this.scope === "other";
      body.innerHTML = `<div class="empty-state"><p>正在加载子类目榜单…</p></div>`;
      try {
        const data = { categories: await fetchRankingCats(this.scope) };
        const cats = data.categories || [];
        if (!cats.length) {
          body.innerHTML = `
            <div class="empty-state">
              <i data-lucide="FolderOpen"></i>
              <p>${isOther ? "其他品类数据空间为空（榜单Data/Raw-其他）" : "榜单Data/Raw 暂无子类目数据"}</p>
              ${isOther ? `
              <div style="display:flex;gap:8px;justify-content:center;margin-top:6px">
                <button class="btn" id="btn-cat-add-empty"><i data-lucide="FolderPlus"></i><span>新建品类</span></button>
                <button class="btn btn-primary" id="btn-cat-upload-empty" disabled title="先新建一个品类，再上传榜单文件"><i data-lucide="Upload"></i><span>上传榜单</span></button>
              </div>
              <p class="hint" style="margin-top:10px">先「新建品类」（如：女装连衣裙），再用卖家精灵导出的 Top100 文件（BSR/NEW 开头 + 日期）上传</p>` : ""}
            </div>`;
          W.initIcons(body);
          if (isOther) {
            body.querySelector("#btn-cat-add-empty").addEventListener("click", () => this.promptNewCat(root));
          }
          return;
        }
        const periodSet = new Set();
        cats.forEach((c) => (c.all || []).forEach((f) => {
          const m = (f.name.match(/(\d{8})/) || [""])[0];
          if (m) periodSet.add(m);
        }));
        const periods = Array.from(periodSet).sort((a, b) => b.localeCompare(a));
        body.innerHTML = `
          <div class="card" style="padding:12px 16px">
            <div style="display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:10px">
              <div class="seg-tabs" id="rk-cats">
                ${cats.map((c, i) => `<button class="${i === 0 ? "is-active" : ""}" data-cat="${esc(c.name)}">${esc(this.displayCat(c.name))}</button>`).join("")}
              </div>
              <div class="seg-tabs" id="rk-type">
                <button class="is-active" data-type="bsr"><i data-lucide="Flame"></i>热卖榜 BSR</button>
                <button data-type="new"><i data-lucide="Sparkles"></i>新品榜 NEW</button>
              </div>
              <div style="display:flex;align-items:center;gap:8px">
                <span style="font-size:13px;color:var(--muted)">数据期</span>
                <select id="rk-period-filter" style="max-width:150px;padding:6px 10px;border:1px solid var(--line);border-radius:6px;background:var(--panel-2);color:var(--ink);font-size:13px">
                  ${periods.length ? periods.map((p) => `<option value="${esc(p)}">${esc(p.slice(0, 4) + "-" + p.slice(4, 6) + "-" + p.slice(6, 8))}</option>`).join("") : `<option value="">暂无数据期</option>`}
                </select>
                ${isOther ? `
                <button class="btn btn-sm" id="btn-cat-add" title="新建空品类目录，Raw-其他 下每个目录即一个榜单 tab">
                  <i data-lucide="FolderPlus"></i><span>新建品类</span>
                </button>
                <button class="btn btn-sm btn-primary" id="btn-cat-upload" title="上传榜单文件到当前品类（文件名需 BSR/NEW 开头 + 日期 + .xlsx/.csv）">
                  <i data-lucide="Upload"></i><span>上传榜单</span>
                </button>
                <input type="file" id="rk-upload-input" accept=".xlsx,.csv" multiple hidden>` : ""}
              </div>
            </div>
          </div>
          <div id="rk-files" style="margin-bottom:14px"></div>
          <div id="rk-table"></div>
        `;
        W.initIcons(body);

        // 状态（periodDate 记录用户手动锁定的数据期日期，空=跟随最新）
        this.rk = { cats, cat: cats[0].name, type: "bsr", file: null, parsed: null, mode: "images", periods, periodDate: periods[0] || "" };

        // 分类 tab（切换保持数据期不变）
        body.querySelectorAll("#rk-cats button").forEach((b) => {
          b.addEventListener("click", () => {
            body.querySelectorAll("#rk-cats button").forEach((x) => x.classList.remove("is-active"));
            b.classList.add("is-active");
            this.rk.cat = b.dataset.cat;
            this.renderRankFiles(body);
          });
        });
        // 榜单类型 tab（切换保持数据期不变）
        body.querySelectorAll("#rk-type button").forEach((b) => {
          b.addEventListener("click", () => {
            body.querySelectorAll("#rk-type button").forEach((x) => x.classList.remove("is-active"));
            b.classList.add("is-active");
            this.rk.type = b.dataset.type;
            this.renderRankFiles(body);
          });
        });
        body.querySelector("#rk-period-filter").addEventListener("change", (e) => {
          this.rk.periodDate = e.target.value;
          this.renderRankFiles(body);
        });

        // 上传榜单文件 / 新建品类（仅「其他品类」页面提供）
        if (isOther) {
          body.querySelector("#btn-cat-upload").addEventListener("click", () => body.querySelector("#rk-upload-input").click());
          body.querySelector("#rk-upload-input").addEventListener("change", async (e) => {
            const files = Array.from(e.target.files || []);
            e.target.value = "";
            if (files.length) await this.handleRankUpload(root, body, files);
          });
          body.querySelector("#btn-cat-add").addEventListener("click", () => this.promptNewCat(root));
        }

        this.renderRankFiles(body);
      } catch (e) {
        body.innerHTML = `<div class="empty-state"><p>加载失败: ${esc(e.message)}</p></div>`;
      }
    },

    async handleRankUpload(root, body, files) {
      const cat = this.rk.cat;
      let ok = 0;
      const errs = [];
      for (const f of files) {
        try {
          const buf = new Uint8Array(await f.arrayBuffer());
          let bin = "";
          for (let i = 0; i < buf.length; i += 0x8000) bin += String.fromCharCode.apply(null, buf.subarray(i, i + 0x8000));
          const res = await W.api("/api/rankings/upload-cat", { method: "POST", body: JSON.stringify({ cat, name: f.name, data: btoa(bin), scope: this.scope }) });
          if (res.ok) ok++;
          else errs.push(`${f.name}: ${res.error || "失败"}`);
        } catch (e) {
          errs.push(`${f.name}: ${e.message || e}`);
        }
      }
      if (ok) W.toast(`已上传 ${ok} 个文件到「${cat}」`, "success");
      errs.forEach((m) => W.toast(m, "error"));
      if (ok) this.renderRankings(root);
    },

    promptNewCat(root) {
      const mask = document.createElement("div");
      mask.className = "modal-mask";
      mask.innerHTML = `
        <div class="modal" style="max-width:400px">
          <div class="modal-head"><h3>新建品类</h3><button class="modal-close" data-act="cancel">×</button></div>
          <div class="modal-body">
            <p class="hint" style="margin:0 0 10px">在 ${this.scope === "other" ? "榜单Data/Raw-其他" : "榜单Data/Raw"} 下创建空品类目录，之后用「上传榜单」为它上传数据。</p>
            <input type="text" id="new-cat-name" placeholder="品类名称，如：女装连衣裙" style="width:100%;padding:8px 10px;border:1px solid var(--line);border-radius:6px;background:var(--panel-2);color:var(--ink);font-size:13px">
          </div>
          <div class="nav-editor-foot" style="justify-content:flex-end">
            <button class="btn" data-act="cancel">取消</button>
            <button class="btn btn-primary" data-act="ok">创建</button>
          </div>
        </div>
      `;
      document.body.appendChild(mask);
      const close = () => mask.remove();
      const input = mask.querySelector("#new-cat-name");
      input.focus();
      const submit = async () => {
        const name = input.value.trim();
        if (!name) return;
        try {
          await W.api("/api/rankings/add-cat", { method: "POST", body: JSON.stringify({ name, scope: this.scope }) });
          W.toast(`品类「${name}」已创建`, "success");
          close();
          this.renderRankings(root);
        } catch (e) {
          W.toast(e.message || "创建失败", "error");
        }
      };
      mask.querySelectorAll("[data-act='cancel']").forEach((b) => b.addEventListener("click", close));
      mask.querySelector("[data-act='ok']").addEventListener("click", submit);
      input.addEventListener("keydown", (e) => { if (e.key === "Enter") submit(); });
    },

    renderRankFiles(body) {
      const cat = this.rk.cats.find((c) => c.name === this.rk.cat);
      if (!cat) return;
      const files = [...(this.rk.type === "bsr" ? cat.bsr : cat.new)]
        .filter((f) => !this.rk.periodDate || (f.name.match(/(\d{8})/) || [""])[0] === this.rk.periodDate);
      // 按日期降序（最新一期在前）
      files.sort((a, b) => (b.name.match(/\d{8}/) || [""])[0].localeCompare((a.name.match(/\d{8}/) || [""])[0]));
      const box = body.querySelector("#rk-files");
      if (!files.length) {
        box.innerHTML = `<div class="hint">${esc(this.displayCat(cat.name))} 暂无${this.rk.type === "bsr" ? "热卖榜" : "新品榜"}文件——点右上角「上传榜单」为该品类上传数据（文件名需 BSR/NEW 开头 + 含 8 位日期 + .xlsx/.csv 后缀）</div>`;
        body.querySelector("#rk-table").innerHTML = `<div class="empty-state"><i data-lucide="Upload"></i><p>暂无数据，等待上传榜单文件</p></div>`;
        W.initIcons(body.querySelector("#rk-table"));
        return;
      }
      // 确定当前展示的数据期：优先用户锁定的日期（若存在于当前列表），否则最新一期
      const periodDate = this.rk.periodDate; // 用户锁定的 YYYYMMDD
      let activeFile = files[0].name; // 默认最新
      if (periodDate && files.some((f) => (f.name.match(/(\d{8})/) || [""])[0] === periodDate)) {
        activeFile = files.find((f) => (f.name.match(/(\d{8})/) || [""])[0] === periodDate).name;
      } else {
        this.rk.periodDate = (files[0].name.match(/(\d{8})/) || [""])[0] || ""; // 记录当前默认期
      }
      box.innerHTML = "";
      // 加载当前展示的数据期
      this.rk.file = { name: activeFile };
      this.loadRankFile(body, cat.name, activeFile);
    },

    async loadRankFile(body, catName, fileName) {
      const tableBox = body.querySelector("#rk-table");
      tableBox.innerHTML = `<div class="empty-state"><p>正在解析 ${esc(this.displayCat(catName))} ${esc(fileName)}…</p></div>`;
      try {
        const resp = await fetch("/api/raw?dir=raw&file=" + encodeURIComponent((this.scope === "other" ? "榜单-其他/" : "榜单/") + catName + "/" + fileName));
        if (!resp.ok) throw new Error("文件读取失败");
        const parsed = await XR.readFile({ name: fileName, arrayBuffer: await resp.arrayBuffer() });
        const sheet = parsed.sheets.find((s) => s.rows.length > 2) || parsed.sheets[0];
        const { headers, rows } = XR.table(sheet);
        if (!rows.length) {
          tableBox.innerHTML = `<div class="empty-state"><p>无数据行</p></div>`;
          return;
        }
        this.rk.parsed = { headers, rows };
        this.renderRankTable(body, catName, fileName);
      } catch (e) {
        tableBox.innerHTML = `<div class="empty-state"><p>解析失败: ${esc(e.message)}</p></div>`;
      }
    },

    renderRankTable(body, catName, fileName) {
      // 同步数据期按钮高亮（当前加载的期）
      const filesBox = body.querySelector("#rk-files");
      if (filesBox) {
        filesBox.querySelectorAll("[data-rk-file]").forEach((b) => {
          b.classList.toggle("btn-primary", b.dataset.rkFile === fileName);
        });
      }
      const { headers, rows } = this.rk.parsed;
      const idx = (re) => {
        for (let i = 0; i < headers.length; i++) if (re.test(String(headers[i]))) return i;
        return null;
      };
      const col = {};
      Object.keys(RANK_COLS).forEach((k) => {
        col[k] = idx(RANK_COLS[k]);
      });

      const dateMatch = fileName.match(/(\d{8})/);
      const dateLabel = dateMatch ? dateMatch[1].replace(/(\d{4})(\d{2})(\d{2})/, "$1-$2-$3") : "";

      // 提取产品数据（含图片）
      const products = rows.map((r, i) => {
        const get = (k) => (col[k] != null ? r[col[k]] : "");
        return {
          rank: i + 1,
          asin: String(get("asin") || "").trim(),
          brand: String(get("brand") || "").trim(),
          title: String(get("title") || "").trim(),
          image: String(get("image") || "").trim(),
          price: XR.num(get("price")),
          reviews: XR.num(get("reviews")),
          rating: XR.num(get("rating")),
          sales: XR.num(get("monthSales")),
          bsrSmall: XR.num(get("bsrSmall")),
          days: XR.num(get("days")),
          listed: String(get("listed") || "").trim(),
          coupon: String(get("coupon") || "").trim(),
        };
      });

      // 亚马逊商品链接
      const amazonLink = (asin) => asin ? `https://www.amazon.com/dp/${encodeURIComponent(asin)}` : "#";
      this.rk.products = products;
      this.rk.visible = RANK_PAGE_SIZE;

      // 筛选/排序状态（同一会话跨数据期保留，字段失效时自动回退）
      if (!this.rk.filter) this.rk.filter = { site: "US", dim: "", val: "", sort: "rank", q: "" };
      const f = this.rk.filter;
      const dims = this.rankRuleDims(products);
      if (f.dim && !dims.some((d) => d.key === f.dim)) { f.dim = ""; f.val = ""; }
      if (f.dim) {
        const dim = dims.find((d) => d.key === f.dim);
        if (f.val && !dim.values.some((v) => v.label === f.val)) f.val = "";
      }
      const filtered = this.applyRankFilters(products, f);
      this.rk.filtered = filtered;
      const stats = this.rankStats(filtered);

      const tableBox = body.querySelector("#rk-table");
      const viewMode = this.rk.mode || "images"; // images | table
      const countText = filtered.length === products.length ? `${products.length} 款产品` : `${filtered.length} / ${products.length} 款产品`;
      const dim = f.dim ? dims.find((d) => d.key === f.dim) : null;
      tableBox.innerHTML = `
        <div class="card rk-filter-card">
          <div class="rk-filter-row">
            <div class="rk-field">
              <label>站点</label>
              <select id="rk-f-site"><option value="US" ${f.site === "US" ? "selected" : ""}>US</option></select>
            </div>
            <div class="rk-field">
              <label>标签维度（标题规则）</label>
              <select id="rk-f-dim">
                <option value="">全部标签（不筛选）</option>
                ${dims.map((d) => `<option value="${esc(d.key)}" ${f.dim === d.key ? "selected" : ""}>${esc(d.name)}</option>`).join("")}
              </select>
            </div>
            <div class="rk-field">
              <label>标签值</label>
              <select id="rk-f-val" ${dim ? "" : "disabled"}>
                <option value="">全部</option>
                ${dim ? dim.values.map((v) => `<option value="${esc(v.label)}" ${f.val === v.label ? "selected" : ""}>${esc(v.label)}</option>`).join("") : ""}
              </select>
            </div>
            <div class="rk-field">
              <label>排序</label>
              <select id="rk-f-sort">
                <option value="rank" ${f.sort === "rank" ? "selected" : ""}>榜单排名</option>
                <option value="priceAsc" ${f.sort === "priceAsc" ? "selected" : ""}>价格从低到高</option>
                <option value="priceDesc" ${f.sort === "priceDesc" ? "selected" : ""}>价格从高到低</option>
                <option value="salesDesc" ${f.sort === "salesDesc" ? "selected" : ""}>月销量从高到低</option>
                <option value="reviewsDesc" ${f.sort === "reviewsDesc" ? "selected" : ""}>评分数从高到低</option>
                <option value="ratingDesc" ${f.sort === "ratingDesc" ? "selected" : ""}>评分从高到低</option>
                <option value="daysAsc" ${f.sort === "daysAsc" ? "selected" : ""}>上架时间新→旧</option>
                <option value="daysDesc" ${f.sort === "daysDesc" ? "selected" : ""}>上架时间旧→新</option>
              </select>
            </div>
            <div class="rk-field rk-field-grow">
              <label>搜索 ASIN / 品牌 / 标题</label>
              <input id="rk-f-q" type="text" value="${esc(f.q)}" placeholder="输入关键词后查询" />
            </div>
            <div class="rk-field">
              <label>&nbsp;</label>
              <div style="display:flex;gap:8px">
                <button class="btn btn-primary btn-sm" id="rk-f-apply">查询</button>
                <button class="btn btn-sm" id="rk-f-clear">清除筛选</button>
              </div>
            </div>
            <div class="rk-field">
              <label>&nbsp;</label>
              <div style="display:flex;gap:8px">
                <button class="btn btn-sm" id="rk-f-refresh"><i data-lucide="RefreshCw"></i>刷新数据</button>
                <button class="btn btn-sm" id="rk-f-csv"><i data-lucide="Download"></i>导出筛选 CSV</button>
              </div>
            </div>
          </div>
          <div class="rk-stats">
            <div class="rk-stat"><strong>${W.fmtNum(filtered.length)}</strong><span>统计样本商品数</span><em>筛选后 / 全榜 ${W.fmtNum(products.length)} 条</em></div>
            <div class="rk-stat"><strong>${esc(stats.avgPrice)}</strong><span>平均价格</span><em>按有价格记录计算</em></div>
            <div class="rk-stat"><strong>${esc(stats.salesTotal)}</strong><span>月销量合计</span><em>按有销量记录汇总</em></div>
            <div class="rk-stat"><strong>${esc(stats.top3Share)}</strong><span>前三品牌链接占比</span><em>基于统计样本链接数</em></div>
          </div>
        </div>
        <div class="card">
          <div style="display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:8px">
            <h2 style="margin:0"><i data-lucide="${this.rk.type === "bsr" ? "Flame" : "Sparkles"}"></i>${esc(this.displayCat(catName))} · ${this.rk.type === "bsr" ? "热卖榜 BSR" : "新品榜 NEW"} <span class="tag blue">${esc(dateLabel)}</span> <span class="tag">${esc(countText)}</span></h2>
            <div class="seg-tabs">
              <button class="${viewMode === "images" ? "is-active" : ""}" data-rank-mode="images" data-lucide-icon="Image"><i data-lucide="Image"></i>图片模式</button>
              <button class="${viewMode === "table" ? "is-active" : ""}" data-rank-mode="table" data-lucide-icon="Table2"><i data-lucide="Table2"></i>表格模式</button>
            </div>
          </div>
          <div id="rk-view-body"></div>
        </div>
      `;
      this.mountRankView(tableBox.querySelector("#rk-view-body"), filtered, amazonLink);

      // 视图切换
      const rerender = () => this.renderRankTable(body, catName, fileName);
      tableBox.querySelectorAll("[data-rank-mode]").forEach((b) => {
        b.addEventListener("click", () => {
          this.rk.mode = b.dataset.rankMode;
          const body2 = tableBox.querySelector("#rk-view-body");
          this.mountRankView(body2, this.rk.filtered || filtered, amazonLink);
          tableBox.querySelectorAll("[data-rank-mode]").forEach((x) => x.classList.toggle("is-active", x === b));
          W.initIcons(tableBox);
        });
      });
      // 筛选事件
      const qInput = tableBox.querySelector("#rk-f-q");
      tableBox.querySelector("#rk-f-site").addEventListener("change", (e) => { f.site = e.target.value; rerender(); });
      tableBox.querySelector("#rk-f-dim").addEventListener("change", (e) => { f.dim = e.target.value; f.val = ""; rerender(); });
      tableBox.querySelector("#rk-f-val").addEventListener("change", (e) => { f.val = e.target.value; rerender(); });
      tableBox.querySelector("#rk-f-sort").addEventListener("change", (e) => { f.sort = e.target.value; rerender(); });
      tableBox.querySelector("#rk-f-apply").addEventListener("click", () => { f.q = qInput.value.trim(); rerender(); });
      qInput.addEventListener("keydown", (e) => { if (e.key === "Enter") { f.q = qInput.value.trim(); rerender(); } });
      tableBox.querySelector("#rk-f-clear").addEventListener("click", () => {
        this.rk.filter = { site: "US", dim: "", val: "", sort: "rank", q: "" };
        rerender();
      });
      tableBox.querySelector("#rk-f-refresh").addEventListener("click", () => this.loadRankFile(body, catName, fileName));
      tableBox.querySelector("#rk-f-csv").addEventListener("click", () => this.exportRankCsv(filtered, catName, dateLabel, this.rk.type));

      W.initIcons(tableBox);
    },

    /* 标题规则标签目录（对齐飞帆 BI #analysis 的标签维度判断逻辑：按商品标题关键词匹配，正则不区分大小写） */
    RANK_TITLE_RULES: [
      { key: "领型", rules: [
        ["Halter", "halter"],
        ["V-Neck", "v[\\s\\-]?neck|vneck"],
        ["Scoop Neck", "scoop"],
        ["Deep V/Plunge", "deep[\\s\\-]?v\\b|plunge|plunging"],
        ["Square Neck", "square"],
        ["Bandeau", "bandeau"],
        ["Strapless", "strapless"],
        ["Sweetheart", "sweetheart"],
        ["High Neck", "high[\\s\\-]?neck"],
        ["Crew Neck", "crew[\\s\\-]?neck"],
      ] },
      { key: "裤型/覆盖", rules: [
        ["High Waist", "high[\\s\\-]?waist(?:ed)?"],
        ["Cheeky", "cheeky"],
        ["Thong", "thong"],
        ["Boy Shorts", "boy[\\s\\-]?shorts?"],
        ["Full Coverage", "full[\\s\\-]?coverage"],
        ["Tummy Control", "tummy[\\s\\-]?control"],
        ["Ruffled", "ruffle"],
      ] },
      { key: "肩带/结构", rules: [
        ["Adjustable Straps", "adjustable[\\s\\-]?straps?"],
        ["Tie Side", "tie[\\s\\-]?side"],
        ["String Tie", "string[\\s\\-]?tie"],
        ["Cross Back", "criss[\\s\\-]?cross|cross[\\s\\-]?back|crossback"],
        ["Removable Pads", "removable[\\s\\-]?(pads?|padded)"],
        ["Push Up", "push[\\s\\-]?up"],
        ["Wireless", "wireless"],
        ["Cutout", "cut[\\s\\-]?out|cutout"],
      ] },
      { key: "袖型", rules: [
        ["Sleeveless", "sleeveless"],
        ["Short Sleeve", "short[\\s\\-]?sleeve"],
        ["Long Sleeve", "long[\\s\\-]?sleeve"],
        ["Cap Sleeve", "cap[\\s\\-]?sleeve"],
        ["Puff Sleeve", "puff[\\s\\-]?sleeve|puffed"],
        ["Bell Sleeve", "bell[\\s\\-]?sleeve"],
      ] },
      { key: "面料", rules: [
        ["Ribbed", "ribbed|rib\\b"],
        ["Textured", "textured?|texture"],
        ["Cotton", "cotton"],
        ["Linen", "linen"],
        ["Chiffon", "chiffon"],
        ["Mesh", "mesh"],
        ["Crochet", "crochet"],
        ["Knit", "knit"],
        ["Satin", "satin"],
        ["Denim", "denim"],
      ] },
      { key: "衣长", rules: [
        ["Crop", "crop"],
        ["Tunic", "tunic"],
        ["Longline", "longline"],
        ["Mini", "mini\\b"],
        ["Midi", "midi\\b"],
        ["Maxi", "maxi\\b"],
      ] },
      { key: "花型/风格", rules: [
        ["Floral", "floral|flower"],
        ["Print/Pattern", "print(?:ed)?|pattern"],
        ["Striped", "strip"],
        ["Solid", "solid"],
        ["Retro/Vintage", "retro|vintage"],
        ["Modest", "modest"],
        ["Plus Size", "plus"],
      ] },
      { key: "品型/场景", rules: [
        ["Bikini", "bikini"],
        ["Swimsuit", "swim[\\s\\-]?suits?"],
        ["Tankini", "tankini"],
        ["One-Piece", "one[\\s\\-]?piece|onepiece"],
        ["Rash Guard", "rash[\\s\\-]?guard"],
        ["Cover Up", "cover[\\s\\-]?ups?\\b"],
      ] },
    ],

    /* 单个商品的标题规则标签：{ 领型: [...], ... } */
    productTitleTags(title) {
      const t = String(title || "");
      const out = {};
      this.RANK_TITLE_RULES.forEach((g) => {
        out[g.key] = [];
        g.rules.forEach(([label, src]) => {
          try { if (new RegExp(src, "i").test(t)) out[g.key].push(label); } catch (e) { /* 忽略非法正则 */ }
        });
      });
      return out;
    },

    /* 商品标题规则标签文本（与飞帆 BI tagsText 同格式），无命中返回空串 */
    rankTagText(p) {
      const tags = this.productTitleTags(p && p.title);
      return Object.entries(tags).filter(([, labels]) => labels.length)
        .map(([dim, labels]) => `${dim}：${labels.join("、")}`).join("；");
    },

    /* 标题规则标签维度（仅保留当前榜单有命中的标签值） */
    rankRuleDims(products) {
      return this.RANK_TITLE_RULES.map((g) => {
        const compiled = g.rules.map(([label, src]) => {
          let re = null;
          try { re = new RegExp(src, "i"); } catch (e) { /* 忽略 */ }
          return { label, re };
        }).filter((r) => r.re && products.some((p) => r.re.test(p.title || "")));
        return {
          key: "rule:" + g.key,
          name: g.key + "（标题规则）",
          values: compiled.map((r) => ({ label: r.label, test: (p) => r.re.test(p.title || "") })),
        };
      }).filter((d) => d.values.length);
    },

    /* 应用筛选 + 排序，返回新数组 */
    applyRankFilters(products, f) {
      const dims = this.rankRuleDims(products);
      let list = products.slice();
      const q = (f.q || "").toLowerCase();
      if (q) list = list.filter((p) => (p.asin + " " + p.brand + " " + p.title).toLowerCase().includes(q));
      if (f.dim) {
        const dim = dims.find((d) => d.key === f.dim);
        const val = dim && dim.values.find((v) => v.label === f.val);
        if (val) list = list.filter((p) => val.test(p));
      }
      const sorters = {
        rank: (a, b) => a.rank - b.rank,
        priceAsc: (a, b) => (a.price ?? Infinity) - (b.price ?? Infinity),
        priceDesc: (a, b) => (b.price ?? -Infinity) - (a.price ?? -Infinity),
        salesDesc: (a, b) => (b.sales ?? -1) - (a.sales ?? -1),
        reviewsDesc: (a, b) => (b.reviews ?? -1) - (a.reviews ?? -1),
        ratingDesc: (a, b) => (b.rating ?? -1) - (a.rating ?? -1),
        daysAsc: (a, b) => (a.days ?? Infinity) - (b.days ?? Infinity),
        daysDesc: (a, b) => (b.days ?? -1) - (a.days ?? -1),
      };
      list.sort(sorters[f.sort] || sorters.rank);
      return list;
    },

    /* 筛选后统计卡数据 */
    rankStats(list) {
      const prices = list.map((p) => p.price).filter((v) => v != null && v > 0);
      const avgPrice = prices.length ? "$" + (prices.reduce((a, b) => a + b, 0) / prices.length).toFixed(2) : "—";
      const sales = list.map((p) => p.sales).filter((v) => v != null);
      const salesTotal = sales.length ? W.fmtNum(sales.reduce((a, b) => a + b, 0)) : "—";
      const brandCount = {};
      list.forEach((p) => { if (p.brand) brandCount[p.brand] = (brandCount[p.brand] || 0) + 1; });
      const brands = Object.entries(brandCount).sort((a, b) => b[1] - a[1]);
      const top3 = brands.slice(0, 3).reduce((a, b) => a + b[1], 0);
      const top3Share = list.length ? Math.round((top3 / list.length) * 100) + "%" : "—";
      return { avgPrice, salesTotal, top3Share };
    },

    /* 导出筛选结果 CSV */
    exportRankCsv(list, catName, dateLabel, type) {
      const cell = (v) => `"${String(v == null ? "" : v).replace(/"/g, '""')}"`;
      const headers = ["榜单排名", "ASIN", "品牌", "商品标题", "价格", "评分", "评分数", "月销量", "小类BSR", "上架天数", "上架时间", "Coupon"];
      const lines = [headers.map(cell).join(",")].concat(
        list.map((p) => [p.rank, p.asin, p.brand, p.title, p.price, p.rating, p.reviews, p.sales, p.bsrSmall, p.days, p.listed, p.coupon].map(cell).join(","))
      );
      const blob = new Blob(["\ufeff" + lines.join("\n")], { type: "text/csv;charset=utf-8" });
      const link = document.createElement("a");
      link.href = URL.createObjectURL(blob);
      link.download = `榜单_${this.displayCat(catName)}_${type === "bsr" ? "BSR" : "NEW"}_${dateLabel || "最新"}.csv`;
      document.body.appendChild(link);
      link.click();
      link.remove();
      setTimeout(() => URL.revokeObjectURL(link.href), 0);
      W.toast(`已导出 ${list.length} 条筛选结果`, "ok");
    },

    /* 详情页 ASIN */
    detailAsinOf(p) {
      const m = ((p && p.detailUrl) || "").match(/\/dp\/([A-Z0-9]+)/i);
      return m ? m[1] : "";
    },

    /* 多键索引：父ASIN优先，子ASIN/详情页ASIN兜底 */
    rankIndex(products) {
      const idx = { byParent: new Map(), byDetail: new Map(), byChild: new Map() };
      const add = (map, key, p) => {
        if (!key) return;
        const old = map.get(key);
        if (!old || p.rank < old.rank) map.set(key, p);
      };
      products.forEach((p) => {
        add(idx.byParent, p.parentAsin, p);
        add(idx.byDetail, this.detailAsinOf(p), p);
        add(idx.byChild, p.asin, p);
      });
      return idx;
    },

    matchRankProduct(p, idx) {
      return idx.byParent.get(p.parentAsin) || idx.byChild.get(p.asin) || idx.byDetail.get(this.detailAsinOf(p));
    },

    /* 榜单视图：分页渲染 + 加载更多 */
    mountRankView(container, products, amazonLink) {
      const visible = this.rk && this.rk.visible ? this.rk.visible : RANK_PAGE_SIZE;
      const slice = products.slice(0, visible);
      let html = this.rk.mode === "table"
        ? this.rankTableHtml(slice, amazonLink)
        : this.rankImagesHtml(slice, amazonLink);
      if (products.length > visible) {
        html += `
          <div style="text-align:center;margin-top:14px">
            <button class="btn btn-primary" id="rk-load-more" data-lucide-icon="ChevronDown">
              <i data-lucide="ChevronDown"></i>加载更多（剩余 ${products.length - visible}）
            </button>
          </div>`;
      }
      container.innerHTML = html;
      W.initIcons(container);
      const moreBtn = container.querySelector("#rk-load-more");
      if (moreBtn) {
        moreBtn.addEventListener("click", () => {
          this.rk.visible = Math.min(products.length, visible + RANK_PAGE_SIZE);
          this.mountRankView(container, products, amazonLink);
        });
      }
    },

    /* 图片模式：TOP100 图片墙，点击跳转亚马逊 */
    rankImagesHtml(products, amazonLink) {
      return `
        <div class="rank-image-grid" style="margin-top:14px">
          ${products.map((p) => `
            <a class="rank-image-card" href="${esc(amazonLink(p.asin))}" target="_blank" rel="noopener" title="${esc(p.title)}" data-rank-img="1">
              <div class="rank-img-wrap">
                <span class="rank-badge">${p.rank}</span>
                ${p.image ? `<img src="${esc(p.image)}" alt="${esc(p.title || p.asin)}" loading="lazy" onerror="this.closest('.rank-image-card').style.opacity='0.35'" />` : `<div class="rank-img-placeholder"><i data-lucide="ImageOff"></i></div>`}
              </div>
              <div class="rank-img-info">
                <div class="rank-img-price">${p.price != null ? "$" + fmtNum(p.price) : "-"}</div>
                <div class="rank-img-title">${esc(p.title || p.asin)}</div>
                <div class="rank-img-tags">${esc(this.rankTagText(p) || "标题未命中规则标签")}</div>
                <div class="rank-img-sales">月销 ${p.sales != null ? fmtNum(p.sales, 0) : "-"} · ${p.reviews != null ? fmtNum(p.reviews, 0) : "-"}评</div>
                <div class="rank-img-rating">${p.rating != null ? "★ " + p.rating.toFixed(1) : ""}${p.bsrSmall != null ? " · BSR " + fmtNum(p.bsrSmall, 0) : ""}</div>
                <div class="rank-img-listed">上架 ${p.listed ? esc(p.listed) : "-"}</div>
              </div>
            </a>
          `).join("")}
        </div>
        <p class="hint" style="margin-top:10px">点击图片查看该产品在亚马逊的详情页（新窗口打开）</p>
      `;
    },

    /* 表格模式 */
    rankTableHtml(products, amazonLink) {
      return `
        <div class="table-wrap" style="max-height:560px;overflow:auto;margin-top:14px">
          <table class="data-table">
            <thead><tr>
              <th>#</th><th>ASIN</th><th>品牌</th><th>标题</th><th>价格</th><th>评论</th><th>评分</th><th>月销</th><th>小类BSR</th><th>上架天数</th><th>Coupon</th>
            </tr></thead>
            <tbody>
              ${products.map((p) => `
                <tr>
                  <td class="num">${p.rank}</td>
                  <td class="num" style="font-size:11.5px"><a href="${esc(amazonLink(p.asin))}" target="_blank" rel="noopener">${esc(p.asin)}</a></td>
                  <td>${esc(p.brand)}</td>
                  <td style="max-width:320px" title="${esc(p.title)}">
                    <div style="max-width:320px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap">${esc(p.title)}</div>
                    <div class="rank-tag-line">${esc(this.rankTagText(p) || "标题未命中规则标签")}</div>
                  </td>
                  <td class="num">${p.price != null ? "$" + fmtNum(p.price) : "-"}</td>
                  <td class="num">${p.reviews != null ? fmtNum(p.reviews, 0) : "-"}</td>
                  <td class="num">${p.rating != null ? p.rating.toFixed(1) : "-"}</td>
                  <td class="num">${p.sales != null ? fmtNum(p.sales, 0) : "-"}</td>
                  <td class="num">${p.bsrSmall != null ? fmtNum(p.bsrSmall, 0) : "-"}</td>
                  <td class="num">${p.days != null ? fmtNum(p.days, 0) : "-"}</td>
                  <td>${p.coupon ? esc(p.coupon) : "-"}</td>
                </tr>`).join("")}
            </tbody>
          </table>
        </div>
      `;
    },

    /* ========== 查看器 ========== */
    async renderViewer(root) {
      const body = root.querySelector("#category-body");
      body.innerHTML = `<div class="empty-state"><p>正在加载报告列表…</p></div>`;
      try {
        const data = await W.api("/api/reports?type=" + (this.scope === "other" ? "榜单-其他" : "榜单"));
        this.reports = (data.files || []).filter((r) => /分析汇总_\d{8}\.xlsx$/i.test(r.name));
        // 按文件分析周期降序（文件名内的 YYYYMMDD），无日期时按修改时间降序
        this.reports.sort((a, b) => {
          const da = (a.name.match(/(\d{8})/) || [""])[0];
          const db = (b.name.match(/(\d{8})/) || [""])[0];
          if (da && db && da !== db) return db.localeCompare(da);
          return (b.mtime || 0) - (a.mtime || 0);
        });
        this.reportPeriods = Array.from(new Set(this.reports.map((r) => (r.name.match(/(\d{8})/) || [""])[0]).filter(Boolean)))
          .sort((a, b) => b.localeCompare(a));
        if (this.reports.length === 0) {
          await this.renderScopeEmptyState(root, body);
          return;
        }
        const outLabel = this.scope === "other" ? "榜单Data/Output-其他" : "榜单Data/Output";
        body.innerHTML = `
          <div class="card">
            <h2><i data-lucide="History"></i>汇总报告（${this.reports.length}）</h2>
            <p class="hint">展示 ${outLabel} 中的全部周度汇总报告，点击查看完整内容${this.scope === "other" ? "" : "。同步只更新榜单原始数据，新报告需在「分析工具」批量分析后点「导出汇总分析报告」生成"}</p>
            <div style="display:flex;align-items:center;gap:8px;margin:10px 0;flex-wrap:wrap">
              <span style="font-size:13px;color:var(--muted)">数据期</span>
              <select id="viewer-period-filter" style="max-width:160px;padding:6px 10px;border:1px solid var(--line);border-radius:6px;background:var(--panel-2);color:var(--ink);font-size:13px">
                <option value="">全部</option>
                ${(this.reportPeriods || []).map((p) => `<option value="${esc(p)}">${esc(p.slice(0, 4) + "-" + p.slice(4, 6) + "-" + p.slice(6, 8))}</option>`).join("")}
              </select>
              ${this.scope === "other"
                ? `<button class="btn btn-sm" id="btn-auto-report-top" style="margin-left:auto"><i data-lucide="RefreshCw"></i><span>用最新榜单数据重新生成</span></button>`
                : ""}
            </div>
            <div id="viewer-auto-status"></div>
            <div id="report-list"></div>
          </div>
          <div id="report-detail"></div>
        `;
        const autoTop = body.querySelector("#btn-auto-report-top");
        if (autoTop) autoTop.addEventListener("click", () => this.autoGenerateReport(root));
        const listEl = body.querySelector("#report-list");
        const renderReportRows = (list) => {
          listEl.innerHTML = "";
          list.forEach((r) => {
            const el = document.createElement("div");
            el.className = "file-row";
            const isXlsx = r.name.toLowerCase().endsWith(".xlsx");
            el.innerHTML = `
              <div class="file-icon ${isXlsx ? "xlsx" : "md"}">
                <i data-lucide="${isXlsx ? "FileSpreadsheet" : "FileText"}"></i>
              </div>
              <div class="file-info">
                <div class="file-name">${esc(r.name)}</div>
                <div class="file-meta">${esc(r.mtime_str)} · ${W.fmtSize(r.size)}</div>
              </div>
              <div class="file-actions">
                <button class="btn btn-sm btn-primary" data-open="${esc(r.name)}"><i data-lucide="Eye"></i>查看</button>
              </div>
            `;
            el.querySelector("[data-open]").addEventListener("click", () => this.openReport(r));
            listEl.appendChild(el);
          });
          W.initIcons(listEl);
        };
        body.querySelector("#viewer-period-filter").addEventListener("change", (e) => {
          const period = e.target.value;
          const list = period
            ? this.reports.filter((r) => (r.name.match(/(\d{8})/) || [""])[0] === period)
            : this.reports;
          renderReportRows(list);
          if (list.length) this.openReport(list[0]);
        });
        const defaultPeriod = "";
        body.querySelector("#viewer-period-filter").value = defaultPeriod;
        const initialList = defaultPeriod
          ? this.reports.filter((r) => (r.name.match(/(\d{8})/) || [""])[0] === defaultPeriod)
          : this.reports;
        renderReportRows(initialList);
        if (initialList.length) this.openReport(initialList[0]);
        W.initIcons(body);
      } catch (e) {
        body.innerHTML = `<div class="empty-state"><p>加载失败: ${esc(e.message)}</p></div>`;
      }
    },

    /* ========== 汇总报告为空时的引导页（仅「其他品类」空间） ========== */
    async renderScopeEmptyState(root, body) {
      const isOther = this.scope === "other";
      if (!isOther) {
        body.innerHTML = `
          <div class="empty-state">
            <i data-lucide="FolderOpen"></i>
            <p>榜单Data/Output 暂无报告</p>
            <p class="hint">使用「分析工具」上传卖家精灵 TOP100 数据生成</p>
          </div>`;
        W.initIcons(body);
        return;
      }
      const rawLabel = "榜单Data/Raw-其他";
      const outLabel = "榜单Data/Output-其他";
      body.innerHTML = `<div class="empty-state"><p>正在读取 ${rawLabel} …</p></div>`;
      let info = { cats: [], files: [], jobs: [], latest: "" };
      try {
        info = await this.collectScopeJobs();
      } catch (e) {
        info.err = e.message || String(e);
      }
      const catGroups = info.cats.filter((c) => (c.all || []).length);
      const hasData = info.jobs.length > 0;
      const latestLabel = info.latest ? info.latest.replace(/(\d{4})(\d{2})(\d{2})/, "$1-$2-$3") : "";
      const catRows = catGroups.map((c) => {
        const chips = (c.all || []).slice(0, 6).map((f) => {
          const d = (f.name.match(/(\d{8})/) || [""])[0];
          const isNew = /^NEW/i.test(f.name);
          return `<span class="tag ${isNew ? "amber" : ""}">${isNew ? "NEW" : "BSR"} ${esc(d ? d.replace(/(\d{4})(\d{2})(\d{2})/, "$2/$3") : "")}</span>`;
        }).join("");
        return `
          <div style="display:flex;align-items:center;gap:8px;padding:8px 10px;border:1px solid var(--line);border-radius:8px;margin-bottom:6px;flex-wrap:wrap">
            <i data-lucide="Folder" style="width:14px;height:14px;color:var(--accent);flex-shrink:0"></i>
            <span style="font-size:13px;font-weight:600">${esc(this.displayCat(c.name))}</span>
            ${chips}
            <span class="hint" style="margin:0 0 0 auto">${(c.all || []).length} 个文件</span>
          </div>`;
      }).join("");

      body.innerHTML = `
        <div class="card" style="max-width:900px;margin:0 auto">
          <h2 style="margin-bottom:6px"><i data-lucide="Sparkles"></i>本期还没有汇总报告</h2>
          <p class="hint" style="margin:0 0 4px">数据空间：${rawLabel} ｜ 报告输出：${outLabel}（独立于主榜单，手动上传）</p>
          <p class="hint" style="margin:0">${hasData
            ? `已检测到 <b>${catGroups.length}</b> 个品类、<b>${info.jobs.length}</b> 个可分析榜单文件，最新数据期 <b>${esc(latestLabel)}</b>。点击「一键生成汇总报告」即可按主榜单完全一致的口径（市场格局 / 定价策略 / 评价健康度 / 榜单异动）产出周报。`
            : "这个数据空间还是空的：先在「子类目榜单」里新建品类并上传卖家精灵导出的 BSR / NEW Top100 文件。"}${info.err ? `<br><span style="color:var(--down)">读取数据清单失败：${esc(info.err)}</span>` : ""}</p>
          <div style="display:flex;gap:10px;flex-wrap:wrap;margin:14px 0 6px">
            ${hasData ? `<button class="btn btn-primary" id="btn-auto-report"><i data-lucide="FileBarChart"></i><span>一键生成汇总报告</span></button>` : ""}
            <button class="btn" id="btn-goto-rankings"><i data-lucide="ListOrdered"></i><span>去上传 / 查看榜单</span></button>
            <button class="btn" id="btn-goto-tool"><i data-lucide="Wand2"></i><span>去分析工具</span></button>
          </div>
          <div id="auto-report-status"></div>
          ${catGroups.length ? `
          <div style="margin-top:14px;padding-top:12px;border-top:1px dashed var(--line)">
            <div style="font-size:13px;font-weight:600;margin-bottom:8px">已上传数据（${info.files.length} 个文件 · ${catGroups.length} 个品类）</div>
            ${catRows}
          </div>` : ""}
        </div>`;

      const goto = (mode) => {
        const btn = root.querySelector(`.seg-tabs button[data-mode="${mode}"]`);
        if (btn) btn.click();
      };
      const rankBtn = body.querySelector("#btn-goto-rankings");
      if (rankBtn) rankBtn.addEventListener("click", () => goto("rankings"));
      const toolBtn = body.querySelector("#btn-goto-tool");
      if (toolBtn) toolBtn.addEventListener("click", () => goto("tool"));
      const autoBtn = body.querySelector("#btn-auto-report");
      if (autoBtn) autoBtn.addEventListener("click", () => this.autoGenerateReport(root));
      W.initIcons(body);
    },

    /* 收集「其他品类」空间里每个品类 × BSR/NEW 的最新一期文件 */
    async collectScopeJobs() {
      const data = { categories: await fetchRankingCats(this.scope) };
      const cats = data.categories || [];
      const files = [];
      cats.forEach((c) => (c.all || []).forEach((f) => {
        files.push({ cat: c.name, name: f.name, date: (f.name.match(/(\d{8})/) || [""])[0] });
      }));
      const dates = files.map((f) => f.date).filter(Boolean).sort();
      const latest = dates.length ? dates[dates.length - 1] : "";
      const jobs = [];
      const seen = new Set();
      cats.forEach((c) => {
        [["BSR", /^BSR/i], ["NEW", /^NEW/i]].forEach(([type, re]) => {
          const list = (c.all || [])
            .filter((f) => re.test(f.name))
            .map((f) => ({ name: f.name, date: (f.name.match(/(\d{8})/) || [""])[0] }))
            .sort((a, b) => b.date.localeCompare(a.date));
          if (!list.length) return;
          const target = list.find((f) => f.date === latest) || list[0];
          const key = c.name + "::" + target.name;
          if (seen.has(key)) return;
          seen.add(key);
          jobs.push({ cat: c.name, name: target.name, date: target.date, type });
        });
      });
      return { cats, files, jobs, latest };
    },

    /* 解析单个榜单文件 → 产品 + 统计 */
    async analyzeScopeFile(job) {
      const resp = await fetch("/api/raw?dir=raw&file=" + encodeURIComponent((this.scope === "other" ? "榜单-其他/" : "榜单/") + job.cat + "/" + job.name));
      if (!resp.ok) throw new Error("读取失败: " + job.name);
      const parsed = await XR.readFile({ name: job.name, arrayBuffer: await resp.arrayBuffer() });
      const sheet = parsed.sheets.find((s) => s.rows.length > 2) || parsed.sheets[0];
      const { headers, rows } = XR.table(sheet);
      const cols = this.detectColumns(headers);
      if (cols.title == null) throw new Error("未识别到标题列: " + job.name);
      const products = rows.map((r) => ({
        title: r[cols.title] || "",
        asin: cols.asin != null ? (r[cols.asin] || "") : "",
        brand: cols.brand != null ? String(r[cols.brand] || "").trim() : "",
        price: cols.price != null ? XR.num(r[cols.price]) : null,
        reviews: cols.reviews != null ? XR.num(r[cols.reviews]) : null,
        newReviews: cols.newReviews != null ? XR.num(r[cols.newReviews]) : null,
        rating: cols.rating != null ? XR.num(r[cols.rating]) : null,
        monthSales: cols.monthSales != null ? XR.num(r[cols.monthSales]) : null,
        salesGrowth: cols.salesGrowth != null ? XR.num(r[cols.salesGrowth]) : null,
        days: cols.days != null ? XR.num(r[cols.days]) : null,
        bsrSmall: cols.bsrSmall != null ? XR.num(r[cols.bsrSmall]) : null,
        image: cols.image != null ? (r[cols.image] || "") : "",
      })).filter((p) => p.title);
      products.forEach((p) => { p.listingKey = this.listingKeyOf(p); });
      if (!products.length) throw new Error("无产品数据: " + job.name);
      const stats = this.computeStats(products);
      stats.featureWords = this.extractFeatureWords(products);
      let moves = null;
      try {
        moves = this.computeRankMoves(job.cat, { name: job.name, products }, job.type);
      } catch (e) { moves = null; }
      return { ...job, products, stats, cols, moves };
    },

    /* 一键分析「其他品类」全部榜单 → 生成汇总报告并写入 Output-其他 */
    async autoGenerateReport(root) {
      const status = root.querySelector("#auto-report-status") || root.querySelector("#viewer-auto-status");
      const btns = root.querySelectorAll("#btn-auto-report, #btn-auto-report-top");
      btns.forEach((b) => (b.disabled = true));
      const setStatus = (msg, pct) => {
        const box = root.querySelector("#auto-report-status") || root.querySelector("#viewer-auto-status");
        if (!box) return;
        box.innerHTML = `
          <div style="margin:10px 0;padding:10px 12px;border:1px solid var(--line);border-radius:8px;background:var(--panel-2)">
            <div style="font-size:12.5px;color:var(--ink-2)">${esc(msg)}</div>
            <div class="progress" style="height:6px;margin-top:8px"><div style="width:${Math.max(2, Math.min(100, pct))}%"></div></div>
          </div>`;
      };
      try {
        setStatus("正在读取榜单文件清单…", 5);
        const info = await this.collectScopeJobs();
        if (!info.jobs.length) throw new Error("暂无榜单文件，请先在「子类目榜单」上传 BSR / NEW Top100 文件");
        setStatus("正在加载上一期榜位基准…", 7);
        try { await this.preloadPrevRanks(info.jobs); } catch (e) { this._prevRanks = null; }
        const entries = [];
        for (let i = 0; i < info.jobs.length; i++) {
          const job = info.jobs[i];
          setStatus(`正在分析 ${this.displayCat(job.cat)} · ${job.type === "NEW" ? "新品榜" : "热卖榜"}（${i + 1}/${info.jobs.length}）…`, 8 + (i / info.jobs.length) * 72);
          try {
            entries.push(await this.analyzeScopeFile(job));
          } catch (e) {
            console.warn("[其他品类] 跳过榜单：", job.name, e);
          }
        }
        if (!entries.length) throw new Error("所有榜单解析失败，请检查文件格式是否为卖家精灵 Top100 导出");
        setStatus("正在生成汇总报告（XLSX）…", 88);
        const latest = info.latest;
        const dateLabel = latest ? latest.replace(/(\d{4})(\d{2})(\d{2})/, "$1-$2-$3") : "";
        const outName = `榜单分析汇总_${latest || new Date().toISOString().slice(0, 10).replace(/-/g, "")}.xlsx`;
        const sheets = this.buildScopeReportSheets(entries, dateLabel);
        const u8 = await window.XlsxBuilder.build({ filename: outName, sheets });
        const b64 = window.XlsxBuilder.u8ToBase64(u8);
        await W.api("/api/export", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ category: this.scope === "other" ? "榜单-其他" : "榜单", filename: outName, base64: b64 }),
        });
        const catCount = new Set(entries.map((e) => e.cat)).size;
        setStatus(`已生成 ${outName}（${catCount} 个品类 / ${entries.length} 个榜单）`, 100);
        W.toast(`汇总报告已生成：${outName}`, "success");
        setTimeout(() => this.renderViewer(root), 700);
      } catch (e) {
        if (status) status.innerHTML = `<div class="hint" style="color:var(--down);margin:8px 0">生成失败：${esc(e.message || e)}</div>`;
        W.toast("生成失败：" + (e.message || e), "error");
      } finally {
        btns.forEach((b) => (b.disabled = false));
      }
    },

    /* 通用（不限品类）汇总报告结构：汇总 sheet + 每品类 sheet */
    buildScopeReportSheets(entries, dateLabel) {
      const S = { t: 1, sec: 2, head: 3, hl: 4, sub: 5, d: 0, row: 6 };
      const fmt = (v, d) => (v == null || isNaN(v) ? "" : Number(v).toFixed(d == null ? 1 : d));
      const fmtInt = (v) => (v == null || isNaN(v) ? "" : Math.round(v));
      const cats = Array.from(new Set(entries.map((e) => e.cat)));
      const bsr = {};
      const nr = {};
      entries.forEach((e) => { (e.type === "NEW" ? nr : bsr)[e.cat] = e; });
      const statsOf = (e) => (e ? e.stats : null);
      const words = (s, n) => (s && s.featureWords ? s.featureWords.slice(0, n).map((w) => w[0]).join("、") : "");
      const priceBand = (s) => {
        if (!s || !s.priceBands) return "";
        const top = [...s.priceBands].sort((a, b) => b.cnt - a.cnt)[0];
        return top && top.cnt ? `$${top.lo}-${top.hi}（${top.pct.toFixed(0)}%）` : "";
      };

      /* ---- 汇总 sheet ---- */
      const rows = [];
      rows.push({ c: ["其他品类周度榜单分析报告", dateLabel, "US 站点", "卖家精灵"], s: [S.t, S.t, S.t, S.t] });
      rows.push({ c: ["导出时间", new Date().toLocaleString("zh-CN", { hour12: false })], s: [S.d, S.d] });
      rows.push({ c: [] });
      rows.push({ c: ["一、品类对比总览"], s: [S.sec] });
      const compareBlock = (label, mapOf) => {
        rows.push({ c: [label], s: [S.sub] });
        rows.push({ c: ["指标", ...cats], s: ["指标", ...cats].map(() => S.head) });
        const metrics = [
          ["产品数", (s) => (s ? s.n : "")],
          ["均价($)", (s) => fmt(s && s.avgPrice)],
          ["中位价($)", (s) => fmt(s && s.medianPrice)],
          ["平均评论", (s) => fmtInt(s && s.avgReviews)],
          ["平均评分", (s) => fmt(s && s.avgRating)],
          ["平均月销", (s) => fmtInt(s && s.avgSales)],
          ["品牌数", (s) => fmtInt(s && s.brandCount)],
          ["Top1品牌", (s) => (s && s.top1Brand) || ""],
          ["Top1销量占比(%)", (s) => fmt(s && s.top1Share)],
          ["Top10销量占比(%)", (s) => fmt(s && s.top10Share)],
          ["零评论占比(%)", (s) => fmt(s && s.zeroReviewPct)],
          ["热卖词(前5)", (s) => words(s, 5)],
        ];
        metrics.forEach(([name, fn]) => {
          const cells = [name, ...cats.map((c) => fn(mapOf(c)))];
          rows.push({ c: cells, s: cells.map((_, i) => (i === 0 ? S.hl : S.row)) });
        });
        rows.push({ c: [] });
      };
      compareBlock("BSR热卖榜", (c) => statsOf(bsr[c]));
      compareBlock("新品榜(NR)", (c) => statsOf(nr[c]));

      rows.push({ c: ["二、各品类关键发现"], s: [S.sec] });
      cats.forEach((c) => {
        const b = bsr[c];
        const n = nr[c];
        rows.push({ c: [`【${c}】`], s: [S.sub] });
        if (b) {
          rows.push({ c: [`市场格局: 热卖榜 ${b.stats.n} 个产品、${fmtInt(b.stats.brandCount)} 个品牌，Top1「${b.stats.top1Brand}」销量占 ${fmt(b.stats.top1Share)}%、Top10 合计 ${fmt(b.stats.top10Share)}%`], s: [S.d] });
          rows.push({ c: [`定价策略: 均价 $${fmt(b.stats.avgPrice)}，中位 $${fmt(b.stats.medianPrice)}，主力价格带 ${priceBand(b.stats)}`], s: [S.d] });
          rows.push({ c: [`评价健康度: 平均评分 ${fmt(b.stats.avgRating)}，平均评论 ${fmtInt(b.stats.avgReviews)}，零评论占比 ${fmt(b.stats.zeroReviewPct)}%，高销量低评论 ${fmtInt(b.stats.highSalesLowRev)} 个`], s: [S.d] });
          rows.push({ c: [`热卖趋势词: ${words(b.stats, 8)}`], s: [S.d] });
        }
        if (n) {
          const diff = b && b.stats.avgPrice != null && n.stats.avgPrice != null ? n.stats.avgPrice - b.stats.avgPrice : null;
          rows.push({ c: [`新品榜机会: 新品 ${n.stats.n} 个，均价 $${fmt(n.stats.avgPrice)}${diff == null ? "" : `（比热卖榜${diff < 0 ? "低" : "高"} $${Math.abs(diff).toFixed(1)}）`}，近 60 天上架 ${fmtInt(n.stats.newCount60)} 个`], s: [S.d] });
          rows.push({ c: [`新品卖点词: ${words(n.stats, 8)}`], s: [S.d] });
        }
        rows.push({ c: [] });
      });

      rows.push({ c: ["三、行动建议"], s: [S.sec] });
      const wordCount = {};
      entries.forEach((e) => (e.stats.featureWords || []).forEach(([w, cnt]) => { wordCount[w] = (wordCount[w] || 0) + cnt; }));
      const topWords = Object.entries(wordCount).sort((a, b) => b[1] - a[1]).slice(0, 10);
      rows.push({ c: ["【建议一】Listing 与主图"], s: [S.hl] });
      rows.push({ c: [`本周跨品类高频词 Top10: ${topWords.map((w) => `${w[0]}(${w[1]})`).join(" | ") || "—"}`], s: [S.d] });
      rows.push({ c: ["标题前 60 字符优先植入高频卖点词，Bullet Points 强化材质/版型/场景，主图对齐该品类 Top 商品的风格。"], s: [S.d] });
      rows.push({ c: [] });
      rows.push({ c: ["【建议二】定价与切入"], s: [S.hl] });
      cats.forEach((c) => {
        const b = bsr[c];
        const n = nr[c];
        if (!b || !n) return;
        const diff = n.stats.avgPrice != null && b.stats.avgPrice != null ? n.stats.avgPrice - b.stats.avgPrice : null;
        rows.push({ c: [`${c}: 热卖均价 $${fmt(b.stats.avgPrice)} / 新品均价 $${fmt(n.stats.avgPrice)}${diff == null ? "" : diff < 0 ? ` → 新品低价切入，可跟随但需控毛利` : ` → 新品溢价切入，需差异化支撑`}`], s: [S.d] });
      });
      rows.push({ c: [] });
      rows.push({ c: ["【建议三】评价与榜位"], s: [S.hl] });
      cats.forEach((c) => {
        const b = bsr[c];
        if (!b) return;
        const moves = b.moves;
        const rise = moves && moves.rises ? moves.rises.length : 0;
        const fresh = moves && moves.newIn ? moves.newIn.length : 0;
        rows.push({ c: [`${c}: 零评论占比 ${fmt(b.stats.zeroReviewPct)}%，高销量低评论 ${fmtInt(b.stats.highSalesLowRev)} 个（留评空间大）${rise + fresh > 0 ? `；本期榜位上升 ${rise} 个、新进 Top100 ${fresh} 个` : ""}`], s: [S.d] });
      });

      const sheets = [{
        name: "汇总",
        rows,
        colWidths: [24, ...cats.map(() => 26)],
      }];

      /* ---- 每品类 sheet ---- */
      const head = ["排名", "ASIN", "品牌", "标题", "价格($)", "评论数", "评分", "月销", "小类BSR", "上架天数"];
      const rowOf = (p, i) => [
        i + 1, p.asin || "", p.brand || "", String(p.title || "").slice(0, 80),
        p.price == null ? "" : Number(p.price.toFixed(2)),
        p.reviews == null ? "" : p.reviews,
        p.rating == null ? "" : Number(p.rating.toFixed(1)),
        p.monthSales == null ? "" : p.monthSales,
        p.bsrSmall == null ? "" : p.bsrSmall,
        p.days == null ? "" : p.days,
      ];
      cats.forEach((c) => {
        const srows = [];
        srows.push({ c: [`${c} · 周度榜单深度分析`, dateLabel], s: [S.t, S.t] });
        srows.push({ c: [] });
        [["BSR", bsr[c]], ["NEW", nr[c]]].forEach(([type, e]) => {
          if (!e) return;
          const s = e.stats;
          const isNew = type === "NEW";
          srows.push({ c: [`${isNew ? "新品榜(NR)" : "BSR热卖榜"} - Top${s.n} 深度分析`], s: [S.hl] });
          srows.push({ c: [`市场格局: 产品 ${s.n} 个，品牌 ${fmtInt(s.brandCount)} 个，Top1「${s.top1Brand}」占 ${fmt(s.top1Share)}%，Top5 占 ${fmt(s.top5Share)}%，Top10 占 ${fmt(s.top10Share)}%`], s: [S.d] });
          srows.push({ c: [`定价策略: 均价 $${fmt(s.avgPrice)}，中位 $${fmt(s.medianPrice)}，P25 $${fmt(s.p25)}，P75 $${fmt(s.p75)}，主力价格带 ${priceBand(s)}`], s: [S.d] });
          srows.push({ c: [`评价健康度: 平均评分 ${fmt(s.avgRating)}，平均评论 ${fmtInt(s.avgReviews)}，月新增评论 ${fmt(s.avgNewReviews)}，零评论 ${fmtInt(s.zeroReview)} 个（${fmt(s.zeroReviewPct)}%），高销量低评论 ${fmtInt(s.highSalesLowRev)} 个`], s: [S.d] });
          srows.push({ c: [`上架结构: 平均上架 ${fmtInt(s.avgDays)} 天，近 60 天上架 ${fmtInt(s.newCount60)} 个，高增长（月销增幅≥50%）${fmtInt(s.highGrowth)} 个`], s: [S.d] });
          srows.push({ c: [`卖点词: ${words(s, 10)}`], s: [S.d] });
          const m = e.moves;
          const moveTotal = m ? (m.rises || []).length + (m.drops || []).length + (m.newIn || []).length : 0;
          if (moveTotal) {
            srows.push({ c: [`榜位异动: 对比上一期，上升 ${(m.rises || []).length} 个，下滑 ${(m.drops || []).length} 个，新进 Top100 ${(m.newIn || []).length} 个`], s: [S.d] });
          } else {
            srows.push({ c: ["榜位异动: 该品类暂无上一期榜单，下一期上传后自动生成对比"], s: [S.d] });
          }
          srows.push({ c: [] });
          srows.push({ c: [`❹ Top${s.n} 产品明细`], s: [S.sub] });
          srows.push({ c: head, s: head.map(() => S.head) });
          e.products.forEach((p, i) => srows.push({ c: rowOf(p, i) }));
          srows.push({ c: [] });
        });
        sheets.push({
          name: this.safeSheetName(c),
          rows: srows,
          colWidths: [8, 14, 18, 46, 10, 10, 8, 10, 10, 10],
        });
      });
      return sheets;
    },

    safeSheetName(name) {
      const s = String(name || "品类").replace(/[\\/?*\[\]:]/g, " ").trim();
      return (s || "品类").slice(0, 28);
    },

    async openReport(report) {
      this.selectedReport = report;
      const body = document.querySelector("#report-detail");
      body.innerHTML = `<div class="empty-state"><p>正在解析 ${esc(report.name)}…</p></div>`;
      try {
        const resp = await fetch("/api/raw?file=" + encodeURIComponent((this.scope === "other" ? "榜单-其他/" : "榜单/") + report.name));
        if (!resp.ok) throw new Error("文件读取失败");
        const buf = await resp.arrayBuffer();
        const parsed = await XR.readFile({ name: report.name, arrayBuffer: buf });
        this.parsed = parsed;
        this.renderReportDetail(body);
      } catch (e) {
        body.innerHTML = `<div class="empty-state"><p>解析失败: ${esc(e.message)}</p></div>`;
      }
    },

    renderReportDetail(body) {
      const p = this.parsed;
      if (!p || !p.sheets || p.sheets.length === 0) {
        body.innerHTML = `<div class="empty-state"><p>无数据</p></div>`;
        return;
      }
      const summary = p.sheets[0];
      const detailSheets = p.sheets.slice(1);
      const dateMatch = (this.selectedReport && this.selectedReport.name.match(/(\d{8})/)) || [];
      const dateLabel = dateMatch[1] ? dateMatch[1].replace(/(\d{4})(\d{2})(\d{2})/, "$1-$2-$3") : "";

      let html = `
        <div class="card">
          <h2><i data-lucide="FileSpreadsheet"></i>${esc(this.selectedReport ? this.selectedReport.name : "")}${dateLabel ? ` <span class="tag blue">${esc(dateLabel)}</span>` : ""}</h2>
      `;
      // 汇总 sheet 智能渲染
      html += this.renderSummarySheet(summary);
      html += `</div>`;

      html += `
        <div style="display:flex;justify-content:flex-end;margin:8px 0">
          <button class="btn btn-sm" type="button" data-collapse-all-top100 aria-expanded="true">
            <i data-lucide="EyeOff"></i><span>批量隐藏产品表</span>
          </button>
        </div>`;

      // 子类目 sheets
      detailSheets.forEach((s) => {
        html += `
          <div class="card">
            <h2><i data-lucide="Layers"></i>${esc(s.name)} <span class="tag">${s.rows.length} 行</span></h2>
            ${this.renderDetailSheet(s)}
          </div>`;
      });
      body.innerHTML = html;
      W.initIcons(body);
      body.querySelectorAll("[data-collapse-toggle]").forEach((btn) => {
        btn.addEventListener("click", () => {
          const target = body.querySelector(`[data-collapse-target="${btn.dataset.collapseToggle}"]`);
          if (!target) return;
          const hidden = target.style.display === "none";
          target.style.display = hidden ? "" : "none";
          btn.setAttribute("aria-expanded", String(!hidden));
          btn.innerHTML = hidden
            ? `<i data-lucide="EyeOff"></i><span>隐藏产品表</span>`
            : `<i data-lucide="Eye"></i><span>显示产品表</span>`;
          W.initIcons(body);
        });
      });
      const allBtn = body.querySelector("[data-collapse-all-top100]");
      if (allBtn) {
        allBtn.addEventListener("click", () => {
          const targets = Array.from(body.querySelectorAll('[data-collapse-target^="top100-"]'));
          const anyVisible = targets.some((el) => el.style.display !== "none");
          targets.forEach((el) => { el.style.display = anyVisible ? "none" : ""; });
          body.querySelectorAll("[data-collapse-toggle]").forEach((btn) => {
            btn.setAttribute("aria-expanded", String(!anyVisible));
            btn.innerHTML = anyVisible
              ? `<i data-lucide="Eye"></i><span>显示产品表</span>`
              : `<i data-lucide="EyeOff"></i><span>隐藏产品表</span>`;
          });
          allBtn.setAttribute("aria-expanded", String(!anyVisible));
          allBtn.innerHTML = anyVisible
            ? `<i data-lucide="Eye"></i><span>批量显示产品表</span>`
            : `<i data-lucide="EyeOff"></i><span>批量隐藏产品表</span>`;
          W.initIcons(body);
        });
      }
    },

    /* 汇总 sheet：键值/分组智能渲染 */
    renderSummarySheet(sheet) {
      const rows = sheet.rows || [];
      if (rows.length === 0) return `<p class="hint">汇总表为空</p>`;

      let html = "";
      let i = 0;

      // 第一行标题
      if (rows[0] && rows[0][0]) {
        const title = String(rows[0][0]).trim();
        const extra = rows[0].slice(1).filter((c) => c !== "").join(" · ");
        html += `<div style="margin-bottom:14px"><div style="font-size:17px;font-weight:700">${esc(title)}</div>${extra ? `<div class="hint" style="margin-top:2px">${esc(extra)}</div>` : ""}</div>`;
        i = 1;
      }

      // 通用解析：区块标题 / 表头+数据表 / 键值行 / 单行文本
      while (i < rows.length) {
        const row = rows[i];
        const cells = row.map((c) => String(c == null ? "" : c).trim());
        const first = cells[0] || "";
        if (!first) { i++; continue; }

        // 区块标题（一、二、三、四…）
        if (/^[一二三四五六七八九十]+、/.test(first)) {
          html += `<div style="font-size:15px;font-weight:700;color:var(--accent-strong);margin:16px 0 8px;padding-bottom:6px;border-bottom:2px solid var(--accent-weak)">${esc(first)}</div>`;
          i++;
          continue;
        }
        // 子区块（BSR热卖榜 / 新品榜 / 【子类目】）
        if (first === "BSR热卖榜" || first === "新品榜(NR)" || first === "新品榜") {
          html += `<div style="font-size:13.5px;font-weight:700;margin:12px 0 6px;color:var(--ink)">${esc(first)}</div>`;
          i++;
          continue;
        }
        if (/^【/.test(first)) {
          html += `<div style="font-size:14px;font-weight:700;margin:14px 0 6px;color:var(--ink);background:var(--panel-2);padding:6px 10px;border-radius:6px">${esc(first)}</div>`;
          i++;
          continue;
        }
        // 表格：当前行是表头（多列且像指标/字段名），后续行为数据 → 渲染为表
        const looksHeader = cells.length >= 2 && cells.some((c) => /指标|排名|品牌|价格|评论|评分|销量|上架|占比|名称|榜单/.test(c));
        if (looksHeader && i + 1 < rows.length) {
          // 收集数据行：列数与表头一致且首列非空，直到遇到新区块/标题/子区块
          const headers = cells;
          const dataRows = [];
          let j = i + 1;
          while (j < rows.length) {
            const r = rows[j].map((c) => String(c == null ? "" : c).trim());
            if (!r[0]) break;
            // 遇到新的区块/子区块/【】标题 → 停止
            if (/^[一二三四五六七八九十]+、/.test(r[0])) break;
            if (r[0] === "BSR热卖榜" || r[0] === "新品榜(NR)" || r[0] === "新品榜" || /^【/.test(r[0])) break;
            // 列数匹配且首列像指标名或数据 → 视为数据行
            if (r.length < 2) break;
            if (/^(均价|平均|中位|P\d|Top品牌|Top|热卖词|产品数|品牌|总|零|高销|评分|评论|月销|Coupon|新品|区间|主力|指标)/.test(r[0]) || /^[\d.%$,\-]+$/.test(r[0])) {
              dataRows.push(r);
              j++;
            } else {
              break;
            }
          }
          if (dataRows.length) {
            html += this.tableHtml(headers, dataRows);
            i = j;
            continue;
          }
          // 表头后无数据行：按普通行处理（fall through）
        }
        // 键值行（指标,值 或 指标,值,值）
        if (cells.length >= 2 && !looksHeader) {
          const key = cells[0];
          const vals = cells.slice(1);
          const isMetric = /率|占比|均价|中位数|P25|P75|评论|评分|月销|销量|品牌|产品数|上架|机会|报价|低出|高出/.test(key);
          html += `<div style="display:flex;gap:10px;padding:3px 0;font-size:13px;flex-wrap:wrap">
            <span style="font-weight:600;color:var(--ink-2);min-width:110px">${esc(key)}</span>
            ${vals.map((v, vi) => `<span style="color:${vi === 0 ? "var(--ink)" : "var(--accent-strong)"};font-family:${isMetric ? "var(--font)" : "inherit"};font-variant-numeric:tabular-nums;font-weight:${vi === 0 ? "500" : "600"}">${esc(v)}</span>`).join("<span style='color:var(--muted)'> | </span>")}
          </div>`;
          i++;
          continue;
        }
        // 普通文本行
        html += `<div style="padding:3px 0;color:var(--ink-2);font-size:13px">${esc(first)}</div>`;
        i++;
      }
      return html;
    },

    tableHtml(headers, dataRows) {
      if (!headers || headers.length === 0) return "";
      const imgCols = headers.map((h, ci) => (/主图|图片/.test(String(h)) ? ci : -1)).filter((ci) => ci >= 0);
      const asinCol = headers.findIndex((h) => /^asin$/i.test(String(h).trim()));
      const cellHtml = (r, ci) => {
        const v = r[ci] || "";
        if (imgCols.includes(ci)) {
          const asin = asinCol >= 0 ? String(r[asinCol] || "").trim() : "";
          if (/^(https?:\/\/|data:image\/)/i.test(String(v))) {
            return `<a href="https://www.amazon.com/dp/${encodeURIComponent(asin)}" target="_blank" rel="noopener" title="${esc(asin || "查看商品")}"><img src="${esc(v)}" alt="${esc(asin || "商品")}" loading="lazy" style="width:44px;height:44px;object-fit:cover;border-radius:6px;display:block" /></a>`;
          }
          return asin ? `<a href="https://www.amazon.com/dp/${encodeURIComponent(asin)}" target="_blank" rel="noopener">${esc(asin)}</a>` : esc(v);
        }
        return esc(v);
      };
      return `
        <div class="table-wrap" style="margin:6px 0 10px">
          <table class="data-table">
            <thead><tr>${headers.map((h) => `<th>${esc(h)}</th>`).join("")}</tr></thead>
            <tbody>
              ${dataRows.map((r) => `<tr>${headers.map((_, ci) => `<td>${cellHtml(r, ci)}</td>`).join("")}</tr>`).join("")}
            </tbody>
          </table>
        </div>`;
    },

    /* 子类目 sheet：按模块分组渲染 */
    renderDetailSheet(sheet) {
      const rows = sheet.rows || [];
      let html = "";
      let currentModule = "";
      let tableRows = [];
      let headers = null;
      let i = 0;
      let toggleSeq = 0;

      const flush = () => {
        if (headers) {
          const table = `<div style="margin:4px 0 10px">${this.tableHtml(headers, tableRows)}</div>`;
          if (/^❹/.test(currentModule)) {
            const toggleId = `top100-${++toggleSeq}`;
            html += `
              <div style="display:flex;justify-content:flex-end;margin:2px 0">
                <button class="btn btn-sm" type="button" data-collapse-toggle="${toggleId}" aria-expanded="true">
                  <i data-lucide="EyeOff"></i><span>隐藏产品表</span>
                </button>
              </div>
              <div data-collapse-target="${toggleId}">${table}</div>`;
          } else {
            html += table;
          }
          headers = null; tableRows = [];
        }
      };

      while (i < rows.length) {
        const row = rows[i];
        const first = (row[0] || "").toString().trim();
        if (!first) { i++; continue; }

        const looksHeaderLike = row.some((c) => /排名|ASIN|标题|价格|评论|销量|评分|上架/.test(String(c))) && row.length >= 4;

        if (/^[❶❷❸❹❺❻❼❽]/.test(first)) {
          flush();
          currentModule = first;
          html += `<div style="font-size:13.5px;font-weight:700;margin:14px 0 6px;color:var(--ink)">${esc(first)}</div>`;
          i++;
          continue;
        }
        if (/^(BSR热卖榜|新品榜\(NR\))\s*-\s*Top\s*\d+\s*深度分析/.test(first)) {
          flush();
          html += `<div style="font-size:15px;font-weight:800;margin:14px 0 8px;padding:8px 12px;background:var(--accent-weak);border-left:4px solid var(--accent);border-radius:6px;color:var(--accent-strong)">${esc(first)}</div>`;
          i++;
          continue;
        }
        if (/^⓿/.test(first) || /^[▲▼]/.test(first)) {
          flush();
          const color = first.startsWith("▼") ? "#e74c3c" : first.startsWith("▲") ? "#27ae60" : "var(--ink)";
          html += `<div style="font-size:13.5px;font-weight:700;margin:12px 0 6px;color:${color}">${esc(first)}</div>`;
          i++;
          continue;
        }
        if (row.length >= 4 && row.every((c, ci) => ci === 0 ? /^(Top|品牌|平均|近|月|评分|价格|Coupon|新品|中位|P\d)/.test(String(c)) : String(c).includes("%") || /^[\d.]+$/.test(String(c)) || c === "")) {
          // 指标行（多列）
          flush();
          html += `<div style="display:flex;flex-wrap:wrap;gap:8px;margin:4px 0">${row.filter((c) => c !== "").map((c) => `<span class="tag">${esc(c)}</span>`).join("")}</div>`;
          i++;
          continue;
        }
        if (/^●/.test(first)) {
          // 风格趋势参考行: ● Halter(22) | B0GCF2YGBX | B088FNMN1Y
          flush();
          const parts = first.split("|").map((s) => s.trim()).filter(Boolean);
          const label = parts[0] || first;
          const refs = parts.slice(1);
          html += `<div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;margin:3px 0;padding:5px 10px;background:var(--panel-2);border-radius:6px">
            <span style="font-weight:600;font-size:13px">${esc(label)}</span>
            ${refs.map((a) => `<a href="${esc(a.startsWith("http") ? a : "https://www.amazon.com/dp/" + a)}" target="_blank" rel="noopener" class="tag blue" style="text-decoration:none">${esc(a.startsWith("http") ? "查看商品" : a)}</a>`).join("")}
          </div>`;
          i++;
          continue;
        }
        if (headers) {
          tableRows.push(row);
          i++;
          continue;
        }
        if (first.includes("|") && !looksHeaderLike) {
          // 单列多指标文本（如 "Top5占比: 16.2% | Top10占比: 26.2% | 品牌数: 38"）
          const parts = first.split("|").map((s) => s.trim()).filter(Boolean);
          if (parts.length > 1) {
            flush();
            html += `<div style="display:flex;flex-wrap:wrap;gap:6px;margin:4px 0">${parts.map((p) => `<span class="tag">${esc(p)}</span>`).join("")}</div>`;
            i++;
            continue;
          }
        }
        if (first.includes(":")) {
          flush();
          const [k, ...rest] = first.split(":");
          html += `<div style="padding:2px 0;font-size:13px"><span style="font-weight:600">${esc(k)}</span><span style="color:var(--ink-2)">: ${esc(rest.join(":"))}</span></div>`;
          i++;
          continue;
        }
        // 表格数据区：识别表头（包含"排名"或"ASIN"等列名）
        if (looksHeaderLike) {
          flush();
          headers = row.map((h, ci) => (h === "" ? `列${ci + 1}` : String(h)));
          tableRows = [];
          i++;
          continue;
        }
        html += `<div style="padding:2px 0;font-size:13px;color:var(--ink-2)">${esc(first)}</div>`;
        i++;
      }
      flush();
      return html || `<p class="hint">无结构化内容</p>`;
    },

    /* ========== 分析工具 ========== */
    renderTool(root) {
      const body = root.querySelector("#category-body");
      const rawLabel = this.scope === "other" ? "榜单Data/Raw-其他" : "榜单Data/Raw";
      body.innerHTML = `
        <div class="card">
          <h2><i data-lucide="UploadCloud"></i>卖家精灵榜单数据分析</h2>
          <p class="hint">通过「从工作区选择」直接读取 ${rawLabel} 中的文件（按下载日期降序），或上传卖家精灵导出的 Top100 xlsx。前端本地完成核心统计：市场格局、定价策略、评价健康度。单个榜单 ≥${MIN_ANALYSIS_PRODUCTS} 条即可正常分析。</p>
          <div class="upload-zone" id="cat-upload">
            <i data-lucide="FileUp"></i>
            <p>点击或拖拽文件到此处（支持多文件批量分析）</p>
            <p class="sub">支持 卖家精灵 TOP100 导出格式（自动识别列名）</p>
          </div>
          <input type="file" id="cat-file" accept=".xlsx,.xls,.csv" multiple hidden />

          <div style="margin-top:14px;padding-top:14px;border-top:1px dashed var(--line)">
            <div style="font-size:13px;font-weight:600;margin-bottom:8px"><i data-lucide="FolderOpen" style="width:14px;height:14px;vertical-align:-2px"></i> 或从工作区选择数据（${rawLabel}）</div>
            <div id="tool-raw-files" style="max-height:260px;overflow-y:auto"></div>
          </div>
        </div>
        <div id="cat-tool-result"></div>
      `;
      const zone = body.querySelector("#cat-upload");
      const input = body.querySelector("#cat-file");
      zone.addEventListener("click", () => input.click());
      input.addEventListener("change", () => {
        if (input.files.length) this.runTool(body, Array.from(input.files));
      });
      ["dragover", "drop"].forEach((ev) => {
        zone.addEventListener(ev, (e) => {
          e.preventDefault();
          if (ev === "dragover") zone.classList.add("dragover");
          else {
            zone.classList.remove("dragover");
            if (e.dataTransfer.files.length) this.runTool(body, Array.from(e.dataTransfer.files));
          }
        });
      });
      zone.addEventListener("dragleave", () => zone.classList.remove("dragover"));

      // 子类目/榜单类型切换（同时刷新 Raw 文件列表）
      const refreshRaw = () => this.loadToolRawFiles(body);
      body.querySelectorAll("[data-tool-cat]").forEach((b) => {
        b.addEventListener("click", () => {
          body.querySelectorAll("[data-tool-cat]").forEach((x) => x.classList.remove("is-active"));
          b.classList.add("is-active");
          W.initIcons(body);
          refreshRaw();
        });
      });
      body.querySelectorAll("[data-tool-type]").forEach((b) => {
        b.addEventListener("click", () => {
          body.querySelectorAll("[data-tool-type]").forEach((x) => x.classList.remove("is-active"));
          b.classList.add("is-active");
          W.initIcons(body);
          refreshRaw();
        });
      });

      this.loadToolRawFiles(body);
      W.initIcons(body);
    },

    /* 加载榜单Data/Raw 中与当前选择的类目+榜单匹配的文件 */
    async loadToolRawFiles(body) {
      const box = body.querySelector("#tool-raw-files");
      const rawLabel = this.scope === "other" ? "榜单Data/Raw-其他" : "榜单Data/Raw";
      box.innerHTML = `<div class="hint">正在加载 ${rawLabel} 文件…</div>`;
      try {
        const data = { categories: await fetchRankingCats(this.scope) };
        const cats = data.categories || [];
        // 汇总所有子类目文件，附上类目信息
        const allFiles = [];
        for (const c of cats) {
          for (const f of c.all) {
            allFiles.push({ cat: c.name, name: f.name, mtime_str: f.mtime_str, mtime: f.mtime || 0 });
          }
        }
        // 按文件内日期降序（最新下载的显示在第一行）
        allFiles.sort((a, b) => {
          const da = (a.name.match(/(\d{8})/) || [""])[0];
          const db = (b.name.match(/(\d{8})/) || [""])[0];
          if (da && db && da !== db) return db.localeCompare(da);
          return (b.mtime || 0) - (a.mtime || 0);
        });
        if (!allFiles.length) {
          box.innerHTML = `<div class="hint">${rawLabel} 暂无文件</div>`;
          return;
        }
        const periods = Array.from(new Set(allFiles.map((f) => (f.name.match(/(\d{8})/) || [""])[0]).filter(Boolean)))
          .sort((a, b) => b.localeCompare(a));
        const savedDate = this._toolRawDate;
        const selectedDate = savedDate === undefined
          ? (periods[0] || "")
          : (savedDate === "" || periods.includes(savedDate) ? savedDate : (periods[0] || ""));
        this._toolRawDate = selectedDate;
        const visibleFiles = selectedDate
          ? allFiles.filter((f) => (f.name.match(/(\d{8})/) || [""])[0] === selectedDate)
          : allFiles;
        const dateLabel = selectedDate
          ? selectedDate.replace(/(\d{4})(\d{2})(\d{2})/, "$1-$2-$3")
          : "全部日期";
        box.innerHTML = `
          <div style="display:flex;align-items:center;gap:8px;margin-bottom:8px;flex-wrap:wrap">
            <label style="display:flex;align-items:center;gap:5px;font-size:12.5px;color:var(--ink-2)">
              数据期
              <select id="tool-raw-date" style="max-width:150px;padding:5px 8px;border:1px solid var(--line);border-radius:6px;background:var(--panel-2);color:var(--ink);font-size:12.5px">
                ${periods.map((p) => `<option value="${esc(p)}" ${p === selectedDate ? "selected" : ""}>${esc(p.slice(0, 4) + "-" + p.slice(4, 6) + "-" + p.slice(6, 8))}</option>`).join("")}
                <option value="" ${selectedDate === "" ? "selected" : ""}>全部日期</option>
              </select>
            </label>
            <label style="display:flex;align-items:center;gap:5px;font-size:12.5px;cursor:pointer;color:var(--ink-2)">
              <input type="checkbox" id="tool-raw-all" style="accent-color:var(--accent)" /> 全选
            </label>
            <button class="btn btn-sm" id="tool-raw-parent-match"><i data-lucide="GitMerge"></i>匹配父体（卖家精灵→西柚→Amazon）</button>
            <button class="btn btn-sm btn-primary" id="tool-raw-batch"><i data-lucide="Play"></i>分析所选（<span id="tool-raw-count">0</span>）</button>
            <span class="hint" style="margin-left:auto">${esc(dateLabel)} · ${visibleFiles.length} 个文件</span>
          </div>
          <div id="tool-raw-parent-status" class="hint" style="display:none;margin:0 0 8px;padding:7px 10px;border:1px solid var(--line);border-radius:7px;background:var(--panel-2)"></div>
          ${visibleFiles.map((f) => {
            const dateMatch = f.name.match(/(\d{8})/);
            const rowDateLabel = dateMatch ? dateMatch[1].replace(/(\d{4})(\d{2})(\d{2})/, "$1-$2-$3") : "";
            const isNew = /^NEW/i.test(f.name);
            return `
            <div style="display:flex;align-items:center;gap:8px;padding:7px 10px;border:1px solid var(--line);border-radius:8px;margin-bottom:6px">
              <input type="checkbox" class="tool-raw-check" value="${esc(f.cat)}::${esc(f.name)}" style="accent-color:var(--accent);flex-shrink:0" />
              <i data-lucide="FileSpreadsheet" style="width:14px;height:14px;color:var(--accent);flex-shrink:0"></i>
              <span class="tag blue" style="flex-shrink:0">${esc(this.displayCat(f.cat))}</span>
              <span class="tag ${isNew ? "amber" : ""}" style="flex-shrink:0">${isNew ? "新品" : "热卖"}</span>
              <span class="tag" style="flex-shrink:0">${esc(rowDateLabel)}</span>
              <span style="flex:1;font-size:12.5px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap" title="${esc(f.name)}">${esc(f.name)}</span>
              <button class="btn btn-sm" data-tool-raw="${esc(f.cat)}::${esc(f.name)}"><i data-lucide="Play"></i>分析</button>
            </div>`;
          }).join("")}
        `;

        // 全选
        const allChk = box.querySelector("#tool-raw-all");
        const checks = box.querySelectorAll(".tool-raw-check");
        const countEl = box.querySelector("#tool-raw-count");
        const updateCount = () => {
          countEl.textContent = box.querySelectorAll(".tool-raw-check:checked").length;
        };
        box.querySelector("#tool-raw-date").addEventListener("change", (e) => {
          this._toolRawDate = e.target.value;
          this.loadToolRawFiles(body);
        });
        allChk.addEventListener("change", () => {
          checks.forEach((c) => (c.checked = allChk.checked));
          updateCount();
        });
        checks.forEach((c) => c.addEventListener("change", updateCount));

        // 解析 类目::文件名
        const parseJob = (val) => {
          const [cat, ...rest] = val.split("::");
          const name = rest.join("::");
          const typeLabel = /^NEW/i.test(name) ? "新品榜 NEW" : "热卖榜 BSR";
          return { cat, name, typeLabel };
        };

        // 单个分析
        box.querySelectorAll("[data-tool-raw]").forEach((b) => {
          b.addEventListener("click", async () => {
            const job = parseJob(b.dataset.toolRaw);
            const btn = b;
            btn.disabled = true;
            btn.innerHTML = `<i data-lucide="Loader" class="spin"></i>解析中`;
            W.initIcons(box);
            try {
              const resp = await fetch("/api/raw?dir=raw&file=" + encodeURIComponent((this.scope === "other" ? "榜单-其他/" : "榜单/") + job.cat + "/" + job.name));
              if (!resp.ok) throw new Error("读取失败");
              const parsed = await XR.readFile({ name: job.name, arrayBuffer: await resp.arrayBuffer() });
              await this.runParsedTool(body, parsed, job.name, job.cat, job.typeLabel);
            } catch (e) {
              W.toast("分析失败: " + e.message, "error");
              btn.disabled = false;
              btn.innerHTML = `<i data-lucide="Play"></i>分析`;
              W.initIcons(box);
            }
          });
        });

        // 批量分析所选（勾选文件，并发读取）
        box.querySelector("#tool-raw-batch").addEventListener("click", async () => {
          const vals = Array.from(box.querySelectorAll(".tool-raw-check:checked")).map((c) => c.value);
          if (!vals.length) { W.toast("请先勾选文件", "error"); return; }
          await this.batchAnalyze(body, vals.map(parseJob));
        });

        // 将卖家精灵的“父ASIN=子ASIN”记录回查为真实父体；卖家精灵 MCP 优先，西柚和 Amazon 兜底
        box.querySelector("#tool-raw-parent-match").addEventListener("click", async () => {
          const btn = box.querySelector("#tool-raw-parent-match");
          const analyzeBtn = box.querySelector("#tool-raw-batch");
          const statusEl = box.querySelector("#tool-raw-parent-status");
          const renderProgress = (s) => {
            const total = Number(s.totalAsins || 0);
            // 任务已结束时一律按 100% 显示：sellersprite-fallback 分支完成时不会更新 covered/queued，
            // 直接用 covered/total 会卡在缓存命中数（如 237/705=34%），误让人以为没跑完
            const finished = s.state === "done";
            const covered = finished ? total : Number(s.covered ?? (total - Number(s.queued || 0)));
            const pct = finished ? 100 : (total ? Math.min(100, Math.max(0, covered / total * 100)) : 100);
            statusEl.innerHTML = `
              <div style="display:flex;align-items:center;justify-content:space-between;gap:12px">
                <span>${esc(s.message || "正在处理…")}</span>
                <strong style="white-space:nowrap">${covered}/${total} · ${pct.toFixed(0)}%</strong>
              </div>
              <div class="progress" style="height:6px;margin-top:7px"><div style="width:${pct}%"></div></div>
              ${total ? `<div class="hint" style="margin-top:6px">查询 ${Number(s.processed || 0)}/${Number(s.queued || 0)} · 成功 ${Number(s.resolved || 0)} · 失败 ${Number(s.failed || 0)}${Number(s.credits || 0) ? ` · ${Number(s.credits)} Credits` : ""}</div>` : ""}
              ${(s.failures || []).length ? `<div class="hint" style="margin-top:4px;color:var(--down)">失败 ASIN：${esc((s.failures || []).slice(0, 5).map((f) => f.asin || f).join("、"))}${(s.failures || []).length > 5 ? " 等" : ""}</div>` : ""}
            `;
          };
          const checked = new Set(Array.from(box.querySelectorAll(".tool-raw-check:checked")).map((c) => c.value));
          const checkedFiles = visibleFiles.filter((f) => checked.has(`${f.cat}::${f.name}`));
          if (!checkedFiles.length) {
            W.toast("请先勾选需要匹配父体的榜单文件", "error");
            return;
          }
          // 父体匹配写回的是 xlsx 的「父ASIN」列；同步生成的 csv 是否带父ASIN要读表头确认
          const prefix = this.scope === "other" ? "榜单-其他/" : "榜单/";
          const filesToFix = checkedFiles.filter((f) => /\.xlsx?$/i.test(f.name))
            .map((f) => ({ cat: f.cat, name: f.name }));
          const csvFiles = checkedFiles.filter((f) => /\.csv$/i.test(f.name));
          const csvWithoutParent = [];
          for (const f of csvFiles) {
            try {
              const resp = await fetch("/api/raw?dir=raw&file=" + encodeURIComponent(prefix + f.cat + "/" + f.name));
              const head = resp.ok ? String(await resp.text()).split(/\r?\n/)[0] || "" : "";
              if (!/父ASIN/.test(head)) csvWithoutParent.push(f);
            } catch {
              csvWithoutParent.push(f);
            }
          }
          const csvSkipped = csvFiles.length - csvWithoutParent.length;
          if (!filesToFix.length) {
            statusEl.style.display = "block";
            if (csvWithoutParent.length) {
              statusEl.innerHTML = `<span style="color:var(--ink-2)"><b>需要先补列。</b>所选 ${csvWithoutParent.length} 个 .csv 是旧版同步产物，没有「父ASIN」列。点一次顶部的「一键同步榜单数据」会自动补全（源站已带父体，不用重新匹配），补全后再分析，榜单升降/新进判断才会按父体算。</span>`;
            } else {
              statusEl.innerHTML = `<span style="color:var(--ink-2)"><b>这一步可以跳过。</b>所选 ${csvFiles.length} 个 .csv 已带「父ASIN」列（源站已解析父体），直接点「分析所选」即可。</span>`;
            }
            return;
          }
          if (csvSkipped > 0) W.toast(`已跳过 ${csvSkipped} 个已带父ASIN的 .csv，仅匹配 ${filesToFix.length} 个 xlsx`, "ok");
          btn.disabled = true;
          analyzeBtn.disabled = true;
          btn.innerHTML = `<i data-lucide="Loader" class="spin"></i>匹配中`;
          statusEl.style.display = "block";
          renderProgress({ message: `正在启动父ASIN匹配（${filesToFix.length} 个文件）…`, totalAsins: 0, processed: 0, queued: 0, resolved: 0, failed: 0 });
          W.initIcons(box);
          let jobId = "";
          try {
            const started = await W.api("/api/rankings/enrich-parent-asins", {
              method: "POST",
              headers: { "Content-Type": "application/json" },
              body: JSON.stringify({ files: filesToFix, scope: this.scope }),
            });
            jobId = started.jobId;
          } catch (e) {
            statusEl.textContent = `启动失败：${e.message}`;
            btn.disabled = false;
            analyzeBtn.disabled = false;
            btn.innerHTML = `<i data-lucide="GitMerge"></i>匹配父体（卖家精灵→西柚→Amazon）`;
            W.initIcons(box);
            return;
          }

          const poll = async () => {
            if (!document.body.contains(box)) return;
            try {
              const s = await W.api("/api/rankings/enrich-parent-asins?jobId=" + encodeURIComponent(jobId));
              renderProgress(s);
              if (s.state === "done" || s.state === "error" || s.running === false && ["done", "error"].includes(s.state)) {
                btn.disabled = false;
                analyzeBtn.disabled = false;
                btn.innerHTML = `<i data-lucide="GitMerge"></i>匹配父体（卖家精灵→西柚→Amazon）`;
                W.initIcons(box);
                if (s.state === "done") {
                  const hasFailures = Number(s.failed || 0) > 0;
                  W.toast(
                    hasFailures
                      ? `父ASIN匹配完成，${Number(s.failed)} 个失败`
                      : Number(s.correctedCells || 0) > 0
                      ? `父ASIN匹配完成，修正 ${s.correctedCells} 个单元格`
                      : `父ASIN检查完成：${s.message || "无需修正"}`,
                    hasFailures ? "error" : "success",
                  );
                  renderProgress({ ...s, message: `${s.message || "父ASIN匹配完成"}，可直接点击“分析所选”` });
                } else {
                  W.toast("父ASIN匹配失败：" + (s.message || "未知错误"), "error");
                }
                return;
              }
            } catch (e) {
              statusEl.textContent = `状态读取失败：${e.message}`;
            }
            setTimeout(poll, 1500);
          };
          setTimeout(poll, 800);
        });

        W.initIcons(box);
      } catch (e) {
        box.innerHTML = `<div class="hint">加载失败: ${esc(e.message)}</div>`;
      }
    },

    /* 预加载上周排名数据：每个子类目取 BSR/NEW 的倒数第二新文件作为上周基准 */
    /* 预加载对比基准排名：对每个子类目+榜单，选择"日期最接近且早于当前分析文件"的文件作为对比基准 */
    async preloadPrevRanks(jobs) {
      try {
        const data = { categories: await fetchRankingCats(this.scope) };
        const prevRanks = {};
        // 收集每个 job 的 (子类目, 榜单类型, 当前文件日期)
        const jobDates = {};
        for (const j of jobs || []) {
          const m = (j.name || "").match(/(\d{8})/);
          if (!m) continue;
          const type = /^NEW/i.test(j.name) ? "NEW" : "BSR";
          const key = j.cat + "|" + type;
          if (!jobDates[key] || m[1] > jobDates[key]) jobDates[key] = m[1];
        }
        for (const c of data.categories || []) {
          const byType = {};
          for (const prefix of ["BSR", "NEW"]) {
            const files = (c.all || []).filter((f) => f.name.toUpperCase().startsWith(prefix));
            const curDate = jobDates[c.name + "|" + prefix];
            // 选择"日期最接近且早于当前日期"的文件
            let prevFile = null;
            let bestDate = "";
            for (const f of files) {
              const fd = (f.name.match(/(\d{8})/) || [""])[0];
              if (!fd) continue;
              if (curDate && fd >= curDate) continue; // 必须早于当前期
              if (fd > bestDate) { bestDate = fd; prevFile = f; }
            }
            if (!prevFile) continue;
            const resp = await fetch("/api/raw?dir=raw&file=" + encodeURIComponent((this.scope === "other" ? "榜单-其他/" : "榜单/") + c.name + "/" + prevFile.name));
            if (!resp.ok) continue;
            const parsed = await XR.readFile({ name: prevFile.name, arrayBuffer: await resp.arrayBuffer() });
            const sheet = parsed.sheets.find((s) => s.rows.length > 2) || parsed.sheets[0];
            const { headers, rows } = XR.table(sheet);
            const cols = this.detectColumns(headers);
            if (cols.asin == null) continue;
            const index = { byParent: new Map(), byDetail: new Map(), byChild: new Map() };
            rows.forEach((r, i) => {
              const add = (map, key) => {
                if (key && !map.has(key)) map.set(key, i + 1);
              };
              const asin = String(r[cols.asin] || "").trim();
              const parent = cols.parentAsin != null ? String(r[cols.parentAsin] || "").trim() : "";
              const url = cols.detailUrl != null ? String(r[cols.detailUrl] || "").trim() : "";
              const dp = (url.match(/\/dp\/([A-Z0-9]+)/i) || [])[1] || "";
              add(index.byParent, parent);
              add(index.byDetail, dp);
              add(index.byChild, asin);
            });
            byType[prefix] = index;
          }
          if (Object.keys(byType).length) prevRanks[c.name] = byType;
        }
        this._prevRanks = prevRanks;
      } catch (e) {
        this._prevRanks = null;
        /* 榜位对比失败不影响主分析 */
      }
    },

    /* 批量分析：并发读取所有文件，逐个解析分析，结果按顺序拼接 */
    async batchAnalyze(body, jobs) {
      const result = body.querySelector("#cat-tool-result");
      result.innerHTML = `<div class="empty-state"><p>正在批量分析 ${jobs.length} 个榜单（并发读取中）…</p></div>`;
      try {
        // 0. 预加载上周排名数据（榜位对比用）
        await this.preloadPrevRanks(jobs);
        // 1. 并发读取所有文件（fetch 并行）
        const fetched = await Promise.all(
          jobs.map(async (j) => {
            const resp = await fetch("/api/raw?dir=raw&file=" + encodeURIComponent((this.scope === "other" ? "榜单-其他/" : "榜单/") + j.cat + "/" + j.name));
            if (!resp.ok) return { job: j, error: "读取失败" };
            return { job: j, buf: await resp.arrayBuffer() };
          })
        );
        // 2. 逐个解析分析（xlsx 解析为 CPU 密集，串行避免卡死页面）
        const htmls = [];
        const exportCache = [];
        for (const item of fetched) {
          if (item.error) { htmls.push(`<div class="card"><p class="hint">${esc(this.displayCat(item.job.cat))}/${esc(item.job.name)}: ${esc(item.error)}</p></div>`); continue; }
          try {
            const parsed = await XR.readFile({ name: item.job.name, arrayBuffer: item.buf });
            const sheet = parsed.sheets.find((s) => s.rows.length > 2) || parsed.sheets[0];
            const { headers, rows } = XR.table(sheet);
            const cols = this.detectColumns(headers);
            if (!cols.title) { htmls.push(`<div class="card"><p class="hint">${esc(item.job.name)}: 未识别到标题列</p></div>`); continue; }
            const products = rows.map((r) => ({
              title: r[cols.title] || "",
              asin: cols.asin != null ? (r[cols.asin] || "") : "",
              brand: cols.brand != null ? String(r[cols.brand] || "").trim() : "",
              price: cols.price != null ? XR.num(r[cols.price]) : null,
              reviews: cols.reviews != null ? XR.num(r[cols.reviews]) : null,
              newReviews: cols.newReviews != null ? XR.num(r[cols.newReviews]) : null,
              rating: cols.rating != null ? XR.num(r[cols.rating]) : null,
              monthSales: cols.monthSales != null ? XR.num(r[cols.monthSales]) : null,
              salesGrowth: cols.salesGrowth != null ? XR.num(r[cols.salesGrowth]) : null,
              days: cols.days != null ? XR.num(r[cols.days]) : null,
              bsr: cols.bsr != null ? XR.num(r[cols.bsr]) : null,
              bsrBig: cols.bsrBig != null ? XR.num(r[cols.bsrBig]) : null,
              bsrSmall: cols.bsrSmall != null ? XR.num(r[cols.bsrSmall]) : null,
              image: cols.image != null ? (r[cols.image] || "") : "",
              listed: cols.listed != null ? (r[cols.listed] || "") : "",
              parentAsin: cols.parentAsin != null ? String(r[cols.parentAsin] || "").trim() : "",
              detailUrl: cols.detailUrl != null ? String(r[cols.detailUrl] || "").trim() : "",
            })).filter((p) => p.title);
            products.forEach((p) => { p.listingKey = this.listingKeyOf(p); });
            if (products.length < MIN_ANALYSIS_PRODUCTS) {
              htmls.push(`<div class="card"><h2><i data-lucide="AlertTriangle"></i>${esc(this.displayCat(item.job.cat))} · ${esc(item.job.typeLabel)} · ${esc(item.job.name)}</h2><p class="hint">仅 ${products.length} 条数据（少于 ${MIN_ANALYSIS_PRODUCTS} 条，无法正常分析）</p></div>`);
              continue;
            }
            const stats = this.computeStats(products);
            stats.featureWords = this.extractFeatureWords(products);
            const moves = this.computeRankMoves(item.job.cat, { name: item.job.name, products }, /^NEW/i.test(item.job.name) ? "NEW" : "BSR");
            const html = this.renderToolResult(item.job.name, item.job.cat, item.job.typeLabel, products, stats, cols, moves);
            htmls.push(html);
            exportCache.push({ cat: item.job.cat, typeLabel: item.job.typeLabel, name: item.job.name, products, stats, cols });
          } catch (e) {
            htmls.push(`<div class="card"><p class="hint">${esc(item.job.name)}: 解析失败 ${esc(e.message)}</p></div>`);
          }
        }
        result.innerHTML = htmls.join("") || `<div class="empty-state"><p>无分析结果</p></div>`;
        W.initIcons(result);
        // 批量分析完成后：在结果区顶部插入"导出汇总分析报告"
        let exportCard = null;
        if (exportCache.length >= 2) {
          exportCard = this.prependSummaryExport(result, exportCache);
        }
        W.toast(`批量分析完成（${jobs.length} 个榜单）${exportCard ? "，点结果顶部「导出汇总分析报告」才会写入汇总报告" : ""}`, "success");
        // 结果区在文件列表下方，自动滚到导出卡片，避免"以为已经生成报告了"
        if (exportCard) setTimeout(() => exportCard.scrollIntoView({ behavior: "smooth", block: "center" }), 120);
      } catch (e) {
        result.innerHTML = `<div class="empty-state"><p>批量分析失败: ${esc(e.message)}</p></div>`;
      }
    },

    /* 在批量结果顶部插入"导出汇总分析报告"卡片 */
    prependSummaryExport(result, cache) {
      const summaryBtn = document.createElement("div");
      summaryBtn.className = "card";
      summaryBtn.style.cssText = "border:2px solid var(--accent);background:var(--accent-weak)";
      summaryBtn.innerHTML = `
        <div style="display:flex;align-items:center;justify-content:space-between;flex-wrap:wrap;gap:10px">
          <div>
            <h2 style="margin:0;color:var(--accent-strong)"><i data-lucide="FileBarChart"></i>汇总分析报告</h2>
            <p class="hint" style="margin-top:4px">这一步只是分析，报告还没落盘。点下方按钮才会生成带样式的 XLSX（汇总 + 子类目 sheet，主图嵌入，标题/表头/重点高亮），保存到 ${this.scope === "other" ? "榜单Data/Output-其他" : "榜单Data/Output"} 后即可在「汇总报告」页签查看。</p>
          </div>
          <button class="btn btn-primary" id="summary-export-btn"><i data-lucide="Download"></i>导出汇总分析报告（XLSX）</button>
        </div>
      `;
      result.insertBefore(summaryBtn, result.firstChild);
      const btn = summaryBtn.querySelector("#summary-export-btn");
      btn.addEventListener("click", async () => {
        btn.disabled = true;
        btn.innerHTML = `<i data-lucide="Loader" class="spin"></i>生成中`;
        W.initIcons(result);
        try {
          // 按类目分组 BSR/NEW
          const bsrByCat = {};
          const newByCat = {};
          for (const c of cache) {
            const isNew = c.typeLabel.includes("新品");
            const target = isNew ? newByCat : bsrByCat;
            target[c.cat] = c;
          }
          const dateStr = this.detectCommonDate(cache);
          const dateLabel = dateStr ? `${dateStr.slice(0, 4)}-${dateStr.slice(4, 6)}-${dateStr.slice(6, 8)}` : "";
          const outName = `榜单分析汇总_${dateStr || new Date().toISOString().slice(0, 10).replace(/-/g, "")}.xlsx`;
          // 构建带样式的 xlsx
          const sheets = this.buildSummarySheets(cache, bsrByCat, newByCat, dateLabel);
          const u8 = await window.XlsxBuilder.build({
            filename: outName,
            sheets,
          });
          const b64 = window.XlsxBuilder.u8ToBase64(u8);
          await W.api("/api/export", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ category: this.scope === "other" ? "榜单-其他" : "榜单", filename: outName, base64: b64 }),
          });
          W.toast(`已导出汇总报告: ${outName}`, "success");
        } catch (e) {
          W.toast("导出失败: " + e.message, "error");
        }
        btn.disabled = false;
        btn.innerHTML = `<i data-lucide="Download"></i>导出汇总分析报告`;
        W.initIcons(result);
      });
      W.initIcons(summaryBtn);
      summaryBtn.dataset.exportCard = "1";
      return summaryBtn;
    },

    /* 从批量结果提取共同日期（多数文件一致的 YYYYMMDD） */
    detectCommonDate(cache) {
      const counts = {};
      for (const c of cache) {
        const m = (c.name || "").match(/(\d{8})/);
        if (m) counts[m[1]] = (counts[m[1]] || 0) + 1;
      }
      let best = "";
      let bestN = 0;
      for (const [d, n] of Object.entries(counts)) {
        if (n > bestN) { best = d; bestN = n; }
      }
      return best;
    },

    /* 构建带样式的汇总分析报告 sheets（参考 20260729 结构 + 颜色渲染） */
    /* 构建带样式的汇总分析报告 sheets（完整对齐 20260729 版本）
       汇总 sheet: 对比总览/共性趋势/关键发现/行动建议
       子类目 sheet: BSR + NEW 两段 × 7模块(市场格局/功能聚类/风格趋势/Top100产品/定价促销/评价健康度/榜位异动) */
    buildSummarySheets(cache, bsrByCat, newByCat, dateLabel) {
      const catOrder = ["坦基尼套装", "比基尼", "连体", "坦基尼上衣"];
      const S = { t: 1, sec: 2, head: 3, hl: 4, sub: 5, d: 0, row: 6 };
      const fmt = (v, d) => (v == null || isNaN(v) ? "" : Number(v).toFixed(d == null ? 1 : d));
      const fmtInt = (v) => (v == null || isNaN(v) ? "" : Math.round(v));
      const statsOf = (e) => (e ? e.stats : null);

      // ===== 汇总 sheet =====
      const sumRows = [];
      const cw = [22, 26, 26, 26, 26];
      sumRows.push({ c: ["Amazon泳装类目周度分析报告", dateLabel, "US站点", "卖家精灵"], s: [S.t, S.t, S.t, S.t] });
      sumRows.push({ c: ["导出时间", new Date().toLocaleString("zh-CN", { hour12: false })], s: [S.d, S.d] });
      sumRows.push({ c: [] });

      // 一、四大子类目对比总览
      sumRows.push({ c: ["一、四大子类目对比总览"], s: [S.sec] });
      const buildCompare = (label, mapFn) => {
        sumRows.push({ c: [label], s: [S.sub] });
        sumRows.push({ c: ["指标", ...catOrder], s: [S.head, S.head, S.head, S.head, S.head] });
        const rows = [
          ["均价($)", (s) => fmt(s && s.avgPrice)],
          ["平均评论", (s) => fmtInt(s && s.avgReviews)],
          ["平均评分", (s) => fmt(s && s.avgRating)],
          ["Top品牌", (s) => (s && s.topBrands ? s.topBrands.slice(0, 3).map((b) => b[0]).join(", ") : "")],
          ["热卖词(前5)", (s) => (s && s.featureWords ? s.featureWords.slice(0, 5).map((w) => w[0]).join(", ") : "")],
          ["产品数", (s) => (s ? s.n : "")],
        ];
        rows.forEach(([name, fn]) => {
          const cells = [name, ...catOrder.map((c) => fn(mapFn(c)))];
          sumRows.push({ c: cells, s: cells.map((_, i) => (i === 0 ? S.hl : S.row)) });
        });
      };
      buildCompare("BSR热卖榜", (c) => statsOf(bsrByCat[c]));
      sumRows.push({ c: [] });
      buildCompare("新品榜(NR)", (c) => statsOf(newByCat[c]));
      sumRows.push({ c: [] });

      // 二、共性趋势判断
      sumRows.push({ c: ["二、共性趋势判断"], s: [S.sec] });
      const trendCounts = {};
      catOrder.forEach((c) => {
        const s = statsOf(bsrByCat[c]);
        if (s && s.featureWords) s.featureWords.forEach(([w, cnt]) => (trendCounts[w] = (trendCounts[w] || 0) + cnt));
      });
      const trendTop = Object.entries(trendCounts).sort((a, b) => b[1] - a[1]).slice(0, 8);
      sumRows.push({ c: ["跨类目共性趋势词: " + trendTop.map((w) => w[0]).join(" > ")], s: [S.hl] });
      sumRows.push({ c: [] });

      // 三、各子类目详情摘要
      sumRows.push({ c: ["三、各子类目详情"], s: [S.sec] });
      for (const c of catOrder) {
        const b = bsrByCat[c];
        const n = newByCat[c];
        if (!b && !n) continue;
        sumRows.push({ c: [`【${c}】`], s: [S.sub] });
        sumRows.push({ c: ["指标", "热卖榜 BSR", "新品榜 NEW"], s: [S.head, S.head, S.head] });
        const rows = [
          ["均价($)", (s) => fmt(s && s.avgPrice)],
          ["平均评论", (s) => fmtInt(s && s.avgReviews)],
          ["平均评分", (s) => fmt(s && s.avgRating)],
          ["平均月销", (s) => fmtInt(s && s.avgSales)],
          ["Top1品牌", (s) => (s ? s.top1Brand : "")],
          ["Top1销量占比(%)", (s) => fmt(s && s.top1Share)],
          ["Top5销量占比(%)", (s) => fmt(s && s.top5Share)],
          ["Top10销量占比(%)", (s) => fmt(s && s.top10Share)],
          ["零评论占比(%)", (s) => fmt(s && s.zeroReviewPct)],
        ];
        rows.forEach(([name, fn]) => {
          sumRows.push({ c: [name, fn(statsOf(b)), fn(statsOf(n))], s: [S.hl, S.d, S.d] });
        });
        const bAvg = b ? b.stats.avgPrice : null;
        const nAvg = n ? n.stats.avgPrice : null;
        if (bAvg != null && nAvg != null) {
          const diff = nAvg - bAvg;
          sumRows.push({ c: [diff < 0 ? `新品均价比热卖低 $${Math.abs(diff).toFixed(1)}（低价切入机会）` : `新品均价比热卖高 $${diff.toFixed(1)}（需差异化支撑）`], s: [S.hl] });
        }
        sumRows.push({ c: [] });
      }

      // 四、本周关键发现
      sumRows.push({ c: ["四、本周关键发现"], s: [S.sec] });
      for (const c of catOrder) {
        const b = bsrByCat[c];
        const n = newByCat[c];
        if (!b && !n) continue;
        sumRows.push({ c: [`▶ ${c}`], s: [S.sub] });
        const bAvg = b ? b.stats.avgPrice : null;
        const nAvg = n ? n.stats.avgPrice : null;
        if (bAvg != null && nAvg != null) {
          const diff = nAvg - bAvg;
          sumRows.push({ c: [`定价: 新品均价($${fmt(nAvg)})比热卖($${fmt(bAvg)})${diff < 0 ? "低出" : "高出"}$${Math.abs(diff).toFixed(1)}`], s: [S.d] });
        }
        if (b && b.stats.topBrands) {
          sumRows.push({ c: [`主导品牌: ${b.stats.topBrands.slice(0, 3).map((x) => x[0]).join(", ")}`], s: [S.d] });
        }
        if (b && b.stats.featureWords) {
          sumRows.push({ c: [`BSR热卖趋势: ${b.stats.featureWords.slice(0, 5).map((w) => w[0]).join(" > ")}`], s: [S.d] });
        }
        sumRows.push({ c: [] });
      }

      // 五、行动建议
      sumRows.push({ c: ["五、行动建议"], s: [S.sec] });
      const allWords = {};
      catOrder.forEach((c) => {
        const s = statsOf(bsrByCat[c]);
        if (s && s.featureWords) s.featureWords.forEach(([w, cnt]) => (allWords[w] = (allWords[w] || 0) + cnt));
      });
      const topWords = Object.entries(allWords).sort((a, b) => b[1] - a[1]).slice(0, 10);
      sumRows.push({ c: ["【建议一】Listing优化 - 标题与主图策略"], s: [S.hl] });
      sumRows.push({ c: [`本周热卖功能词Top10: ${topWords.map((w) => `${w[0]}(${w[1]})`).join(" | ")}`], s: [S.d] });
      sumRows.push({ c: ["建议在标题前60字符优先植入高频功能词，在Bullet Points中强化核心卖点，主图对齐Top风格（纯白底/沙滩场景）。"], s: [S.d] });
      sumRows.push({ c: [] });
      sumRows.push({ c: ["【建议二】定价策略 - 切入点选择"], s: [S.hl] });
      catOrder.forEach((c) => {
        const b = bsrByCat[c];
        const n = newByCat[c];
        const bAvg = b ? b.stats.avgPrice : null;
        const nAvg = n ? n.stats.avgPrice : null;
        if (bAvg != null) sumRows.push({ c: [`${c}(热卖): 均价$${fmt(bAvg)}`], s: [S.d] });
        if (nAvg != null) sumRows.push({ c: [`${c}(新品): 均价$${fmt(nAvg)}`], s: [S.d] });
      });
      sumRows.push({ c: ["建议: 避开<$15低毛利区间，在主流$20-$40带内定价。中位数±$5 + Coupon(10-20% OFF) 适合新品起量。"], s: [S.d] });
      sumRows.push({ c: [] });
      sumRows.push({ c: ["【建议三】广告投放 - 盯防竞品异动"], s: [S.hl] });
      sumRows.push({ c: ["1. 搜索词拦截: 高频功能词和品牌词设置SP词组/精准匹配，配合商品定位广告防守。"], s: [S.d] });
      sumRows.push({ c: ["2. 竞品攻击: 评论<100但月销>500的ASIN，在其核心词上加大投放抢占份额。"], s: [S.d] });
      sumRows.push({ c: ["3. 趋势品测试: 新品榜突围的新功能/款式趋势词，低预算自动广告快速验证。"], s: [S.d] });
      sumRows.push({ c: ["4. 品牌防御: Top10大卖品牌设置品牌否定关键词。"], s: [S.d] });
      sumRows.push({ c: [] });

      const summarySheet = { name: "汇总", rows: sumRows, colWidths: cw };

      // ===== 子类目 sheets（BSR + NEW 两段 × 7模块，含榜位异动） =====
      const catSheets = [];
      for (const c of catOrder) {
        const b = bsrByCat[c];
        const n = newByCat[c];
        if (!b && !n) continue;
        const rows = [];
        const cw2 = [12, 16, 18, 46, 12, 12, 10, 12, 12, 14];
        rows.push({ c: [`【${c}】周度榜单分析`], s: [S.t] });
        rows.push({ c: [`数据日期: ${dateLabel} | Amazon US | 卖家精灵TOP100`], s: [S.d] });
        rows.push({ c: [] });

        // 单段分析（BSR 或 NEW）
        const buildSegment = (segLabel, entry) => {
          if (!entry) return;
          const s = entry.stats;
          const prod = entry.products;
          const brandPct = (v) => (s.totalSales ? ((v || 0) / s.totalSales) * 100 : 0);
          rows.push({ c: [`${segLabel} - Top ${s.n} 深度分析`], s: [S.hl] });

          // ❶ 市场格局与竞争
          rows.push({ c: ["❶ 市场格局与竞争 Landscape"], s: [S.sec] });
          rows.push({ c: [`Top5销量占比: ${fmt(s.top5Share, 1)}% | Top10销量占比: ${fmt(s.top10Share, 1)}% | 品牌数: ${s.brandCount} | Top1品牌销量占比: ${fmt(s.top1Share, 1)}%`], s: [S.d] });
          rows.push({ c: [`品牌格局(按销量): ${s.topBrands.map((x) => `${x[0]}(${fmt(x[1], 0)}款/${fmtInt((x[2] || 0) / 30)}日销/${fmt(brandPct(x[2]), 1)}%)`).join(" | ")}`], s: [S.d] });
          rows.push({ c: [`平均上架: ${fmtInt(s.avgDays)}天 | 近60天新品(上架≤60天): ${s.newCount60 != null ? s.newCount60 : 0}个`], s: [S.d] });
          rows.push({ c: [s.top5Share < 40 ? "✅ 分散型市场，新品破局机会较大" : "⚠ 头部集中市场，需差异化切入"], s: [S.hl] });
          rows.push({ c: [] });

          // ❷ 产品卖点与功能聚类
          rows.push({ c: ["❷ 产品卖点与功能聚类 Feature Analysis"], s: [S.sec] });
          const fw = s.featureWords || [];
          if (fw.length) {
            rows.push({ c: [fw.slice(0, 6).map((w) => `${w[0]}(${w[1]})`).join(" | ")], s: [S.row] });
            if (fw.length > 6) rows.push({ c: [fw.slice(6, 12).map((w) => `${w[0]}(${w[1]})`).join(" | ")], s: [S.row] });
            // 高频卖点组合
            rows.push({ c: [`高频卖点组合: ${fw.slice(0, 5).map((w) => w[0].toLowerCase().replace(/\s+/g, "_")).join(" + ")}`], s: [S.d] });
          }
          rows.push({ c: [] });

          // ❸ 风格/领型/裤型/肩带趋势
          rows.push({ c: ["❸ 风格/领型/裤型/肩带趋势（含参考ASIN）"], s: [S.sec] });
          const styleTrends = this.extractStyleTrends(prod);
          if (styleTrends.neckline.length) {
            rows.push({ c: ["Neckline: " + styleTrends.neckline.map((x) => `${x.label}(${x.count})`).join(" | ")], s: [S.hl] });
            styleTrends.neckline.slice(0, 4).forEach((x) => {
              rows.push({ c: [`● ${x.label}(${x.count})`, ...x.asins.slice(0, 2).map((a) => `https://www.amazon.com/dp/${a}`)], s: [S.d, S.d, S.d] });
            });
          }
          if (styleTrends.bottoms.length) {
            rows.push({ c: ["Bottom: " + styleTrends.bottoms.map((x) => `${x.label}(${x.count})`).join(" | ")], s: [S.hl] });
          }
          if (styleTrends.straps.length) {
            rows.push({ c: ["Strap: " + styleTrends.straps.map((x) => `${x.label}(${x.count})`).join(" | ")], s: [S.hl] });
          }
          rows.push({ c: [] });

          // ❹ Top 100 产品一览（主图嵌入 XLSX）
          rows.push({ c: [`❹ Top ${s.n} 产品一览（含主图+上架时间）`], s: [S.sec] });
          rows.push({ c: ["排名", "主图", "ASIN", "品牌", "商品标题", "价格($)", "评论数", "大类BSR", "小类BSR", "评分", "月销量", "月新增评论", "上架时间"], s: Array(13).fill(S.head) });
          prod.slice(0, s.n).forEach((p, i) => {
            const imgUrl = p.image || "";
            const newRev = p.newReviews != null ? Math.round(p.newReviews) : "";
            rows.push({
              c: [i + 1, "", p.asin || "", p.brand || "", p.title || "", p.price != null ? p.price : "", p.reviews != null ? Math.round(p.reviews) : "", p.bsrBig != null ? p.bsrBig : "", p.bsrSmall != null ? p.bsrSmall : "", p.rating != null ? p.rating.toFixed(1) : "", p.monthSales != null ? Math.round(p.monthSales) : "", newRev, p.listed || ""],
              s: [S.row, S.d, S.d, S.d, S.d, S.row, S.d, S.d, S.d, S.d, S.d, S.d, S.d],
              imgs: imgUrl ? { 1: { src: imgUrl, width: 72, height: 72 } } : {},
            });
          });
          rows.push({ c: [] });

          // ❺ 定价策略与促销
          rows.push({ c: ["❺ 定价策略与促销"], s: [S.sec] });
          rows.push({ c: [`均价 $${fmt(s.avgPrice, 2)} | 中位数 $${fmt(s.medianPrice, 2)} | P25/P75: $${fmt(s.p25, 2)}/$${fmt(s.p75, 2)} | 主力带: $${fmt(s.priceBands && s.priceBands.length ? s.priceBands.reduce((a, b) => (b.cnt > a.cnt ? b : a), s.priceBands[0]).lo : null, 0)}-$${fmt(s.priceBands && s.priceBands.length ? s.priceBands.reduce((a, b) => (b.cnt > a.cnt ? b : a), s.priceBands[0]).hi : null, 0)}`], s: [S.row] });
          rows.push({ c: [`价格带分布: ${(s.priceBands || []).filter((x) => x.cnt > 0).map((x) => `$${x.lo}-$${x.hi === 100 ? "100+" : x.hi}:${x.cnt}`).join(" | ")}`], s: [S.d] });
          rows.push({ c: [] });

          // ❻ 评价健康度与增长信号
          rows.push({ c: ["❻ 评价健康度与增长信号"], s: [S.sec] });
          rows.push({ c: [`平均评论: ${fmt(s.avgReviews, 1)} | 平均评分: ${fmt(s.avgRating, 1)} | 月新增评论(均值): ${fmt(s.avgNewReviews, 1)} | 零评论: ${fmt(s.zeroReviewPct, 1)}%`], s: [S.row] });
          rows.push({ c: [`评分分布(按有评分商品数): ${["4.5+", "4.0-4.4", "<4.0"].map((k) => `${k}:${(s.ratingDist && s.ratingDist[k]) || 0}`).join(" | ")}`], s: [S.d] });
          rows.push({ c: [`高增长(月销量增长率≥50%): ${s.highGrowth != null ? s.highGrowth : 0}个 / 该列有数据 ${s.highGrowthKnown != null ? s.highGrowthKnown : 0}个 | 低评论高销量: ${s.highSalesLowRev} | 零评论占比: ${fmt(s.zeroReviewPct, 1)}%`], s: [S.d] });
          rows.push({ c: [] });

          // ❼ 榜位异动 - 与上周期对比
          if (this._prevRanks) {
            rows.push({ c: ["❼ 榜位异动 - 与上周期对比"], s: [S.sec] });
            const moves = this.computeRankMoves(c, entry, segLabel.includes("新品") ? "NEW" : "BSR");
            const cov = moves.parentCoverage != null ? Math.round(moves.parentCoverage * 100) : null;
            rows.push({ c: [`匹配口径：父ASIN（父体覆盖 ${cov != null ? cov + "%" : "-"}）${cov != null && cov < 60 ? " · 该文件缺「父ASIN」列，异动按子体匹配，可能失真" : ""}`], s: [S.d] });
            if (moves.rises.length) {
              rows.push({ c: [`▲ ${segLabel} 排名上升 >20 位 (${moves.rises.length}个)`], s: [S.hl] });
              rows.push({ c: ["主图", "ASIN", "现排名", "前周", "上升", "品牌", "标题", "价格", "月销量"], s: Array(9).fill(S.head) });
              moves.rises.forEach((m) => {
                rows.push({
                  c: ["", m.asin || m.listingKey, m.cur, m.prev, "+" + (m.prev - m.cur), m.brand || "", (m.title || "").slice(0, 40), m.price != null ? m.price : "", m.sales != null ? m.sales : ""],
                  s: [S.row, S.d, S.d, S.d, S.hl, S.d, S.d, S.d, S.d],
                  imgs: m.image ? { 0: { src: m.image, width: 64, height: 64 } } : {},
                });
              });
            }
            if (moves.newIn.length) {
              rows.push({ c: [`▲ ${segLabel} 新进 TOP100 (${moves.newIn.length}个)`], s: [S.hl] });
              rows.push({ c: ["主图", "ASIN", "现排名", "前周", "变化", "品牌", "标题", "价格", "月销量"], s: Array(9).fill(S.head) });
              moves.newIn.forEach((m) => {
                rows.push({
                  c: ["", m.asin || m.listingKey, m.cur, "未入榜", "新进 TOP100", m.brand || "", (m.title || "").slice(0, 40), m.price != null ? m.price : "", m.sales != null ? m.sales : ""],
                  s: [S.row, S.d, S.d, S.d, S.hl, S.d, S.d, S.d, S.d],
                  imgs: m.image ? { 0: { src: m.image, width: 64, height: 64 } } : {},
                });
              });
            }
            if (moves.drops.length) {
              rows.push({ c: [`▼ ${segLabel} 排名下降 >20 位 (${moves.drops.length}个)`], s: [S.hl] });
              rows.push({ c: ["主图", "ASIN", "现排名", "前周", "下降", "品牌", "标题", "价格", "月销量"], s: Array(9).fill(S.head) });
              moves.drops.forEach((m) => {
                rows.push({
                  c: ["", m.asin || m.listingKey, m.cur, m.prev, "-" + (m.cur - m.prev), m.brand || "", (m.title || "").slice(0, 40), m.price != null ? m.price : "", m.sales != null ? m.sales : ""],
                  s: [S.row, S.d, S.d, S.d, S.hl, S.d, S.d, S.d, S.d],
                  imgs: m.image ? { 0: { src: m.image, width: 64, height: 64 } } : {},
                });
              });
            }
            if (!moves.rises.length && !moves.newIn.length && !moves.drops.length) {
              rows.push({ c: ["本期无 >20 位的上升/下降，也无新进 TOP100"], s: [S.d] });
            }
            rows.push({ c: [] });
          } else {
            rows.push({ c: ["❼ 榜位异动 - 与上周期对比"], s: [S.sec] });
            rows.push({ c: ["未加载上一期榜单，无法计算异动（不代表没有异动）"], s: [S.d] });
            rows.push({ c: [] });
          }
        };

        // BSR 段
        buildSegment("BSR热卖榜", b);
        // NEW 段
        buildSegment("新品榜(NR)", n);

        catSheets.push({ name: c, rows, colWidths: cw2 });
      }

      return [summarySheet, ...catSheets];
    },

    /* 从产品标题提取风格趋势（领型/裤型/肩带，参考20260729 ❸模块） */
    extractStyleTrends(products) {
      const neckline = [
        ["Halter", /halter/i],
        ["V-Neck", /v-?neck/i],
        ["Scoop Neck", /scoop ?neck/i],
        ["Deep V/Plunge", /deep ?v|plunge/i],
        ["Square Neck", /square ?neck/i],
        ["Bandeau", /bandeau/i],
        ["Strapless", /strapless/i],
        ["Sweetheart", /sweetheart/i],
        ["High Neck", /high ?neck/i],
      ];
      const bottoms = [
        ["High Waist", /high ?waist/i],
        ["Cheeky", /cheeky/i],
        ["Thong", /thong/i],
        ["Boy Shorts", /boy ?short/i],
        ["Full Coverage", /full ?cover/i],
        ["Tummy Control", /tummy ?control/i],
        ["Ruffled", /ruffl/i],
      ];
      const straps = [
        ["Adjustable Straps", /adjustable ?strap/i],
        ["Tie Side", /tie ?side/i],
        ["String Tie", /string ?tie/i],
        ["Cross Back", /cross ?back/i],
        ["Removable Pads", /removable ?pad/i],
        ["Push Up", /push ?up/i],
        ["Wireless", /wireless/i],
      ];
      const count = (dict) => {
        const out = [];
        dict.forEach(([label, re]) => {
          const matched = products.filter((p) => re.test(String(p.title || "")));
          if (matched.length) {
            out.push({ label, count: matched.length, asins: matched.slice(0, 3).map((p) => p.asin) });
          }
        });
        return out.sort((a, b) => b.count - a.count);
      };
      return { neckline: count(neckline), bottoms: count(bottoms), straps: count(straps) };
    },

    /* 计算榜位异动（对比当前文件之前最近一期，BSR/NEW 通用） */
    computeRankMoves(catName, entry, type) {
      const results = { rises: [], drops: [], newIn: [] };
      try {
        const cur = entry.products || [];
        if (!cur.length) return results;
        const dateStr = (entry.name || "").match(/(\d{8})/);
        if (!dateStr) return results;
        // 基准期取自预加载的 this._prevRanks（按 类别 + 类型 索引），不按当期文件名推算日期
        const prevRanks = (this._prevRanks || {})[catName] && (this._prevRanks[catName])[type];
        if (!prevRanks) return results;
        cur.forEach((p, i) => {
          const curRank = i + 1;
          if (curRank > 100) return;
          const prev = this.matchRankProduct(p, prevRanks);
          const move = { asin: p.asin, listingKey: this.listingKeyOf(p), cur: curRank, brand: p.brand, title: p.title, price: p.price, sales: p.monthSales, image: p.image || "" };
          if (prev == null) {
            results.newIn.push({ ...move, prev: null, diff: null, isNew: true });
            return;
          }
          const diff = prev - curRank;
          if (diff >= 20) results.rises.push({ ...move, prev, diff, isNew: false });
          else if (diff <= -20) results.drops.push({ ...move, prev, diff, isNew: false });
        });
        results.rises.sort((a, b) => (b.prev - b.cur) - (a.prev - a.cur));
        results.drops.sort((a, b) => (a.cur - a.prev) - (b.cur - b.prev));
        results.newIn.sort((a, b) => a.cur - b.cur);
        // 父体覆盖率：没有「父ASIN」列时只能退回按子体匹配，异动会失真（同一链接换子体会被当成新进）
        const withParent = cur.filter((p) => String(p.parentAsin || "").trim()).length;
        results.parentCoverage = cur.length ? withParent / cur.length : 0;
      } catch (e) { /* 忽略 */ }
      return results;
    },

    /* 从产品标题提取泳装功能词频率（参考类目分析SOP 4.2 产品卖点与功能聚类） */
    extractFeatureWords(products) {
      const DICT = [
        ["Bikini", /bikini/i],
        ["High Waist", /high ?waist/i],
        ["Swimsuit", /swimsuit|swim suit/i],
        ["Tankini", /tankini/i],
        ["Tummy Control", /tummy ?control/i],
        ["One-Piece", /one ?piece/i],
        ["String Tie", /string ?tie/i],
        ["Halter", /halter/i],
        ["Push Up", /push ?up/i],
        ["V-Neck", /v-?neck/i],
        ["Removable Pads", /removable ?pad/i],
        ["Cheeky", /cheeky/i],
        ["Textured/Ribbed", /textur|ribbed/i],
        ["Floral/Print", /floral|print|pattern/i],
        ["Ruffled", /ruffl/i],
        ["Wireless", /wireless/i],
        ["Cutout", /cut ?out/i],
        ["Retro", /retro|vintage/i],
        ["Modest", /modest/i],
        ["Rash Guard", /rash ?guard/i],
        ["Cover Up", /cover ?up/i],
        ["Crochet", /crochet/i],
        ["Strapless", /strapless/i],
        ["Plus Size", /plus ?size/i],
        ["Adjustable Straps", /adjustable ?strap/i],
        ["Scoop Neck", /scoop ?neck/i],
        ["Deep V", /deep ?v/i],
        ["Bandeau", /bandeau/i],
        ["Ribbed", /ribbed/i],
        ["Tie Side", /tie ?side/i],
      ];
      const counts = {};
      products.forEach((p) => {
        const t = String(p.title || "");
        DICT.forEach(([label, re]) => {
          if (re.test(t)) counts[label] = (counts[label] || 0) + 1;
        });
      });
      return Object.entries(counts).sort((a, b) => b[1] - a[1]).slice(0, 10);
    },

    /* 生成汇总分析报告 CSV（参考 20260729 格式及类目分析SOP分析内容） */
    buildSummaryCSV(cache, bsrByCat, newByCat, dateStr) {
      const catOrder = ["坦基尼套装", "比基尼", "连体", "坦基尼上衣"];
      const rows = [];
      const push = (arr) => rows.push(arr);
      const escv = (v) => {
        const s2 = String(v == null ? "" : v);
        return /[",\n]/.test(s2) ? `"${s2.replace(/"/g, '""')}"` : s2;
      };
      const dateLabel = dateStr ? `${dateStr.slice(0, 4)}-${dateStr.slice(4, 6)}-${dateStr.slice(6, 8)}` : "";
      const statsOf = (entry) => entry ? entry.stats : null;
      const fmt = (v, d) => (v == null || isNaN(v) ? "" : Number(v).toFixed(d == null ? 1 : d));
      const fmtInt = (v) => (v == null || isNaN(v) ? "" : Math.round(v));

      // 标题
      push([`Amazon泳装类目周度分析报告`, dateLabel, "US站点", "卖家精灵"]);
      push(["导出时间", new Date().toLocaleString("zh-CN", { hour12: false })]);
      push([]);

      // 一、四大子类目对比总览（BSR 热卖榜）
      push(["一、四大子类目对比总览"]);
      push(["BSR热卖榜"]);
      push(["指标", ...catOrder]);
      const bsrRow = (label, fn) => {
        push([label, ...catOrder.map((c) => fn(statsOf(bsrByCat[c])))]);
      };
      bsrRow("均价($)", (s) => fmt(s && s.avgPrice));
      bsrRow("平均评论", (s) => fmtInt(s && s.avgReviews));
      bsrRow("平均评分", (s) => fmt(s && s.avgRating));
      bsrRow("Top品牌", (s) => (s && s.topBrands ? s.topBrands.slice(0, 3).map((b) => b[0]).join(", ") : ""));
      bsrRow("热卖词(前5)", (s) => (s && s.featureWords ? s.featureWords.slice(0, 5).map((w) => w[0]).join(", ") : ""));
      bsrRow("产品数", (s) => (s ? s.n : ""));
      push([]);
      // 新品榜
      push(["新品榜(NR)"]);
      push(["指标", ...catOrder]);
      const newRow = (label, fn) => {
        push([label, ...catOrder.map((c) => fn(statsOf(newByCat[c])))]);
      };
      newRow("均价($)", (s) => fmt(s && s.avgPrice));
      newRow("平均评论", (s) => fmtInt(s && s.avgReviews));
      newRow("平均评分", (s) => fmt(s && s.avgRating));
      newRow("Top品牌", (s) => (s && s.topBrands ? s.topBrands.slice(0, 3).map((b) => b[0]).join(", ") : ""));
      newRow("热卖词(前5)", (s) => (s && s.featureWords ? s.featureWords.slice(0, 5).map((w) => w[0]).join(", ") : ""));
      newRow("产品数", (s) => (s ? s.n : ""));
      push([]);

      // 共性趋势判断：跨类目高频功能词
      push(["二、共性趋势判断"]);
      const trendCounts = {};
      catOrder.forEach((c) => {
        const s = statsOf(bsrByCat[c]);
        if (s && s.featureWords) {
          s.featureWords.forEach(([w, cnt]) => {
            trendCounts[w] = (trendCounts[w] || 0) + cnt;
          });
        }
      });
      const trendTop = Object.entries(trendCounts).sort((a, b) => b[1] - a[1]).slice(0, 8);
      push(["跨类目共性趋势词: " + trendTop.map((w) => w[0]).join(" > ")]);
      push([]);

      // 三、各子类目详情
      push(["三、各子类目详情"]);
      for (const c of catOrder) {
        const b = bsrByCat[c];
        const n = newByCat[c];
        if (!b && !n) continue;
        push([`【${c}】`]);
        push(["指标", "热卖榜 BSR", "新品榜 NEW"]);
        const row = (label, fn) => push([label, fn(statsOf(b)), fn(statsOf(n))]);
        row("产品数", (s) => (s ? s.n : ""));
        row("均价($)", (s) => fmt(s && s.avgPrice));
        row("中位数($)", (s) => fmt(s && s.medianPrice));
        row("P25($)", (s) => fmt(s && s.p25));
        row("P75($)", (s) => fmt(s && s.p75));
        row("平均评论", (s) => fmtInt(s && s.avgReviews));
        row("平均评分", (s) => fmt(s && s.avgRating));
        row("平均月销", (s) => fmtInt(s && s.avgSales));
        row("总月销", (s) => fmtInt(s && s.totalSales));
        row("品牌数", (s) => (s ? s.brandCount : ""));
        row("Top1品牌", (s) => (s ? s.top1Brand : ""));
        row("Top1销量占比(%)", (s) => fmt(s && s.top1Share));
        row("Top5销量占比(%)", (s) => fmt(s && s.top5Share));
        row("Top10销量占比(%)", (s) => fmt(s && s.top10Share));
        row("零评论占比(%)", (s) => fmt(s && s.zeroReviewPct));
        row("高销低评机会品", (s) => (s ? s.highSalesLowRev : ""));
        row("平均上架天数", (s) => fmtInt(s && s.avgDays));
        // 功能词
        if (b && b.stats.featureWords) {
          push(["热卖榜功能词", ...b.stats.featureWords.slice(0, 8).map((w) => `${w[0]}(${w[1]})`)]);
        }
        if (n && n.stats.featureWords) {
          push(["新品榜功能词", ...n.stats.featureWords.slice(0, 8).map((w) => `${w[0]}(${w[1]})`)]);
        }
        // Top10 品牌
        if (b && b.stats.topBrands) {
          push(["热卖榜 Top10品牌", ...b.stats.topBrands.map((x) => x[0])]);
        }
        if (n && n.stats.topBrands) {
          push(["新品榜 Top10品牌", ...n.stats.topBrands.map((x) => x[0])]);
        }
        // 定价洞察（参考SOP 4.5 定价策略）
        const bAvg = b ? b.stats.avgPrice : null;
        const nAvg = n ? n.stats.avgPrice : null;
        if (bAvg != null && nAvg != null) {
          const diff = nAvg - bAvg;
          push([diff < 0 ? `新品均价比热卖低 $${Math.abs(diff).toFixed(1)}（低价切入机会）` : `新品均价比热卖高 $${diff.toFixed(1)}（需差异化支撑）`]);
        }
        push([]);
      }

      // 四、产品明细（各子类目 BSR 前50）
      push(["四、产品明细（热卖榜 BSR Top50）"]);
      for (const c of catOrder) {
        const b = bsrByCat[c];
        if (!b) continue;
        push([`【${c}】热卖榜`]);
        push(["排名", "ASIN", "品牌", "标题", "价格($)", "评论数", "评分", "月销量", "上架天数"]);
        b.products.slice(0, 50).forEach((p, i) => {
          push([i + 1, p.asin || "", p.brand || "", p.title || "", p.price != null ? p.price : "", p.reviews != null ? Math.round(p.reviews) : "", p.rating != null ? p.rating.toFixed(1) : "", p.monthSales != null ? Math.round(p.monthSales) : "", p.days != null ? Math.round(p.days) : ""]);
        });
        push([]);
      }

      return rows.map((r) => r.map(escv).join(",")).join("\n");
    },

    /* 从已解析文件执行分析（Raw 选择用） */
    async runParsedTool(body, parsed, fileName, jobCat, jobTypeLabel) {
      const result = body.querySelector("#cat-tool-result");
      result.innerHTML = `<div class="empty-state"><p>正在分析 ${esc(fileName)}…</p></div>`;
      try {
        const selCat = jobCat || (body.querySelector("[data-tool-cat].is-active") ? body.querySelector("[data-tool-cat].is-active").dataset.toolCat : "比基尼");
        const typeLabel = jobTypeLabel || (body.querySelector("[data-tool-type].is-active") ? (body.querySelector("[data-tool-type].is-active").dataset.toolType === "bsr" ? "热卖榜 BSR" : "新品榜 NEW") : "热卖榜 BSR");
        await this.preloadPrevRanks([{ cat: selCat, name: fileName }]);

        const sheet = parsed.sheets.find((s) => s.rows.length > 2) || parsed.sheets[0];
        const { headers, rows } = XR.table(sheet);
        if (rows.length === 0) throw new Error("未找到数据行");

        const cols = this.detectColumns(headers);
        if (!cols.title) throw new Error("未识别到标题列，请确认是卖家精灵导出文件");

        const products = rows.map((r) => ({
          title: r[cols.title] || "",
          asin: cols.asin != null ? (r[cols.asin] || "") : "",
          brand: cols.brand != null ? String(r[cols.brand] || "").trim() : "",
          price: cols.price != null ? XR.num(r[cols.price]) : null,
          reviews: cols.reviews != null ? XR.num(r[cols.reviews]) : null,
          rating: cols.rating != null ? XR.num(r[cols.rating]) : null,
          monthSales: cols.monthSales != null ? XR.num(r[cols.monthSales]) : null,
          newReviews: cols.newReviews != null ? XR.num(r[cols.newReviews]) : null,
          salesGrowth: cols.salesGrowth != null ? XR.num(r[cols.salesGrowth]) : null,
          days: cols.days != null ? XR.num(r[cols.days]) : null,
          bsr: cols.bsr != null ? XR.num(r[cols.bsr]) : null,
          image: cols.image != null ? (r[cols.image] || "") : "",
          parentAsin: cols.parentAsin != null ? String(r[cols.parentAsin] || "").trim() : "",
          detailUrl: cols.detailUrl != null ? String(r[cols.detailUrl] || "").trim() : "",
        })).filter((p) => p.title);
        products.forEach((p) => { p.listingKey = this.listingKeyOf(p); });

        if (products.length < MIN_ANALYSIS_PRODUCTS) {
          result.innerHTML = `<div class="empty-state"><p>该文件仅 ${products.length} 条数据（少于 ${MIN_ANALYSIS_PRODUCTS} 条，无法正常分析）</p></div>`;
          return;
        }

        const stats = this.computeStats(products);
        stats.featureWords = this.extractFeatureWords(products);
        const moves = this.computeRankMoves(selCat, { name: fileName, products }, typeLabel.includes("新品") ? "NEW" : "BSR");
        result.innerHTML = this.renderToolResult(fileName, selCat, typeLabel, products, stats, cols, moves);
        W.initIcons(result);
      } catch (e) {
        result.innerHTML = `<div class="empty-state"><p>分析失败: ${esc(e.message)}</p></div>`;
      }
    },

    /* 批量分析：按文件自动归类到所选子类目+榜单，或按文件名识别 */
    async runTool(body, files) {
      const result = body.querySelector("#cat-tool-result");

      // 上传文件按文件名自动识别类目/榜单
      // 注意: 比基尼和坦基尼套装的文件都叫 Sets，无法靠文件名区分 → 默认归为比基尼（坦基尼套装文件通常带(1)后缀，可据此区分）
      const identify = (name) => {
        let cat = "比基尼";
        let type = "bsr";
        const n = name;
        if (/连体|One-?Piece/i.test(n)) cat = "连体";
        else if (/坦基尼上衣|Tops/i.test(n)) cat = "坦基尼上衣";
        else if (/坦基尼套装|Tankini.*Set/i.test(n)) cat = "坦基尼套装";
        else if (/\(1\)|(1)\)/i.test(n) && /Sets/i.test(n)) cat = "坦基尼套装";
        if (/^NEW/i.test(n)) type = "new";
        else if (/^BSR/i.test(n)) type = "bsr";
        return { cat, type, typeLabel: type === "bsr" ? "热卖榜 BSR" : "新品榜 NEW" };
      };

      const jobs = files.map((f) => {
        const id = identify(f.name);
        return { cat: id.cat, name: f.name, typeLabel: id.typeLabel };
      });
      await this.preloadPrevRanks(jobs);

      result.innerHTML = `<div class="empty-state"><p>正在解析 ${files.length} 个文件…</p></div>`;
      try {
        const analyses = [];
        for (const f of files) {
          const { cat, type, typeLabel: tl } = identify(f.name);
          const parsed = await XR.readFile(f);
          const sheet = parsed.sheets.find((s) => s.rows.length > 2) || parsed.sheets[0];
          const { headers, rows } = XR.table(sheet);
          if (rows.length === 0) throw new Error(`「${f.name}」未找到数据行`);

          const cols = this.detectColumns(headers);
          if (!cols.title) throw new Error(`「${f.name}」未识别到标题列`);

          const products = rows.map((r) => ({
            title: r[cols.title] || "",
            asin: cols.asin != null ? (r[cols.asin] || "") : "",
            brand: cols.brand != null ? String(r[cols.brand] || "").trim() : "",
            price: cols.price != null ? XR.num(r[cols.price]) : null,
            reviews: cols.reviews != null ? XR.num(r[cols.reviews]) : null,
            rating: cols.rating != null ? XR.num(r[cols.rating]) : null,
            monthSales: cols.monthSales != null ? XR.num(r[cols.monthSales]) : null,
            newReviews: cols.newReviews != null ? XR.num(r[cols.newReviews]) : null,
            salesGrowth: cols.salesGrowth != null ? XR.num(r[cols.salesGrowth]) : null,
            days: cols.days != null ? XR.num(r[cols.days]) : null,
            bsr: cols.bsr != null ? XR.num(r[cols.bsr]) : null,
            image: cols.image != null ? (r[cols.image] || "") : "",
            parentAsin: cols.parentAsin != null ? String(r[cols.parentAsin] || "").trim() : "",
            detailUrl: cols.detailUrl != null ? String(r[cols.detailUrl] || "").trim() : "",
          })).filter((p) => p.title);
          products.forEach((p) => { p.listingKey = this.listingKeyOf(p); });

          if (products.length < MIN_ANALYSIS_PRODUCTS) {
            analyses.push({ file: f.name, cat, typeLabel: tl, products, stats: null, tooFew: true });
          } else {
            const stats = this.computeStats(products);
            stats.featureWords = this.extractFeatureWords(products);
            const moves = this.computeRankMoves(cat, { name: f.name, products }, type === "new" ? "NEW" : "BSR");
            analyses.push({ file: f.name, cat, typeLabel: tl, products, stats, moves });
          }
        }

        // 渲染：单文件直接显示；多文件分组显示
        result.innerHTML = analyses.map((a) => a.tooFew
          ? `<div class="card"><h2><i data-lucide="AlertTriangle"></i>${esc(a.file)}</h2><p class="hint">该文件仅 ${a.products.length} 条数据（少于 ${MIN_ANALYSIS_PRODUCTS} 条，无法正常分析）</p></div>`
          : this.renderToolResult(a.file, a.cat, a.typeLabel, a.products, a.stats, null, a.moves)).join("");
        W.initIcons(result);
        // 多文件分析后提供汇总导出
        const okAnalyses = analyses.filter((a) => !a.tooFew);
        if (okAnalyses.length >= 2) {
          this.prependSummaryExport(result, okAnalyses.map((a) => ({ cat: a.cat, typeLabel: a.typeLabel, name: a.file, products: a.products, stats: a.stats })));
        }
      } catch (e) {
        result.innerHTML = `<div class="empty-state"><p>分析失败: ${esc(e.message)}</p></div>`;
      }
    },

    detectColumns(headers) {
      const idx = (re) => {
        for (let i = 0; i < headers.length; i++) {
          if (re.test(String(headers[i]))) return i;
        }
        return null;
      };
      return {
        title: idx(/标题|title/i),
        asin: idx(/^asin$|asin码|商品编码/i),
        brand: idx(/品牌|brand/i),
        price: idx(/^价格|^price|^售价/i),
        reviews: idx(/^评分数$|^评论数$|^评论$|reviews?$/i),
        newReviews: idx(/^月新增评分数$|^月新增评论$|new ?reviews?/i),
        rating: idx(/^评分$|^rating$|^星级$/i),
        monthSales: idx(/^月销量$|^月销$|month.*sale/i),
        days: idx(/^上架天数$|^上架$|days? ?on ?amazon/i),
        bsr: idx(/^大类bsr$|^小类bsr$|^bsr$/i),
        bsrBig: idx(/^大类bsr$/i),
        bsrSmall: idx(/^小类bsr$/i),
        image: idx(/^商品主图$|^主图$/i),
        listed: idx(/^上架时间$|^listing ?date|street ?date/i),
        parentAsin: idx(/^父ASIN$/i),
        detailUrl: idx(/商品详情页链接|详情页链接/i),
      };
    },

    extractBrand(title) {
      const m = String(title).match(/^([A-Za-z0-9&\-']+)/);
      return m ? m[1] : "未知";
    },

    /* 多变体稳定主键：父ASIN优先，子ASIN/详情页ASIN兜底（跨期多键综合判断同一链接） */
    listingKeyOf(p) {
      return (p.parentAsin || this.detailAsinOf(p) || p.asin || "").trim();
    },

    computeStats(products) {
      const n = products.length;
      const prices = products.map((p) => p.price).filter((v) => v != null).sort((a, b) => a - b);
      const reviews = products.map((p) => p.reviews).filter((v) => v != null);
      const ratings = products.map((p) => p.rating).filter((v) => v != null);
      const sales = products.map((p) => p.monthSales).filter((v) => v != null);
      const newRevs = products.map((p) => p.newReviews).filter((v) => v != null);

      // 品牌格局（占有率按品牌月销量合计计算，商品数保留作参考）
      const brandMap = {};
      const INVALID_BRANDS = new Set(["", "generic", "unknown", "none", "n/a", "null", "未填写", "无品牌", "未知"]);
      const brandOf = (p) => {
        const raw = String(p.brand || "").trim();
        const b = INVALID_BRANDS.has(raw.toLowerCase()) ? "" : raw;
        return b;
      };
      products.forEach((p) => {
        const b = brandOf(p);
        if (b) brandMap[b] = (brandMap[b] || 0) + 1;
      });
      const brands = Object.entries(brandMap).sort((a, b) => b[1] - a[1]);

      const sum = (arr) => arr.reduce((a, b) => a + b, 0);
      const avg = (arr) => (arr.length ? sum(arr) / arr.length : null);
      const totalSales = sum(sales);
      const percentile = (arr, p) => {
        if (!arr.length) return null;
        const idx = Math.min(arr.length - 1, Math.max(0, Math.round((p / 100) * (arr.length - 1))));
        return arr[idx];
      };

      // 品牌月销量汇总，按销量排序后计算占比
      const salesByBrand = {};
      products.forEach((p) => {
        const b = brandOf(p);
        const v = p.monthSales;
        if (!b || v == null || !(v > 0)) return;
        salesByBrand[b] = (salesByBrand[b] || 0) + v;
      });
      const salesBrands = Object.entries(salesByBrand).sort((a, b) => b[1] - a[1]);
      const top1 = salesBrands[0] || brands[0] || ["-", 0];
      const shareOf = (list) => (totalSales ? (list.reduce((a, [, v]) => a + v, 0) / totalSales) * 100 : 0);
      const topBrands = (salesBrands.length ? salesBrands : brands).map(([b, v]) => [b, brandMap[b] || 0, salesBrands.length ? v : 0]);

      // 价格带
      const bands = [0, 10, 15, 20, 25, 30, 40, 50, 100];
      const priceBands = bands.slice(0, -1).map((lo, i) => {
        const hi = bands[i + 1];
        const cnt = prices.filter((v) => v >= lo && v < hi).length;
        return { lo, hi, cnt, pct: prices.length ? (cnt / prices.length) * 100 : 0 };
      });

      // 评价分布
      const revBands = [
        { lo: 0, hi: 50, label: "0-50" },
        { lo: 50, hi: 200, label: "50-200" },
        { lo: 200, hi: 500, label: "200-500" },
        { lo: 500, hi: 1000, label: "500-1000" },
        { lo: 1000, hi: Infinity, label: "1000+" },
      ];
      const reviewDist = revBands.map((b) => ({
        ...b,
        cnt: reviews.filter((v) => v >= b.lo && v < b.hi).length,
      }));

      const zeroReview = products.filter((p) => p.reviews == null || p.reviews === 0).length;
      const highSalesLowRev = products.filter((p) => p.monthSales != null && p.monthSales > 300 && (p.reviews == null || p.reviews < 100)).length;

      // 上架天数
      const days = products.map((p) => p.days).filter((v) => v != null);

      // 近 60 天新品数（上架天数 ≤ 60）
      const newCount60 = products.filter((p) => p.days != null && p.days <= 60).length;
      // 评分分布：分母为有评分商品数
      const ratingDist = {
        "4.5+": ratings.filter((v) => v >= 4.5).length,
        "4.0-4.4": ratings.filter((v) => v >= 4.0 && v < 4.5).length,
        "<4.0": ratings.filter((v) => v < 4.0).length,
      };
      // 高增长：月销量增长率 ≥ 50% 的商品数
      // 口径 2026-09-29 由运营确认；XR.num 已去掉百分号，故阈值为 50 而非 0.5
      // 注意：该列在 Raw 表里可能只覆盖部分商品，故同时返回有数据的样本数，避免「2 个」被误读成 2/100
      const highGrowth = products.filter((p) => p.salesGrowth != null && p.salesGrowth >= 50).length;
      const highGrowthKnown = products.filter((p) => p.salesGrowth != null).length;

      return {
        n,
        avgPrice: avg(prices),
        medianPrice: percentile(prices, 50),
        p25: percentile(prices, 25),
        p75: percentile(prices, 75),
        avgReviews: avg(reviews),
        avgRating: avg(ratings),
        avgNewReviews: avg(newRevs),
        avgSales: avg(sales),
        totalSales,
        brandCount: brands.length,
        top1Brand: top1[0],
        top1Share: shareOf(salesBrands.slice(0, 1)),
        top5Share: shareOf(salesBrands.slice(0, 5)),
        top10Share: shareOf(salesBrands.slice(0, 10)),
        priceBands,
        reviewDist,
        ratingDist,
        newCount60,
        highGrowth,
        highGrowthKnown,
        zeroReview,
        zeroReviewPct: n ? (zeroReview / n) * 100 : 0,
        highSalesLowRev,
        avgDays: avg(days),
        topBrands: topBrands.slice(0, 10),
      };
    },

    /* 分析结果里的榜单异动卡片（BSR / NEW 都输出；排名上升与新进分开） */
    movesPanelHtml(moves, typeLabel) {
      if (!moves) return "";
      const headers = ["主图", "ASIN", "现排名", "前周", "变化", "品牌", "标题"];
      const rowsFor = (list) => list.map((m) => [
        m.image || "",
        m.asin || m.listingKey || "",
        m.cur,
        m.prev != null ? m.prev : "未入榜",
        m.isNew ? "新进 Top100" : (m.prev - m.cur > 0 ? "+" + (m.prev - m.cur) : (m.prev - m.cur)),
        m.brand || "",
        (m.title || "").slice(0, 40),
      ]);
      const table = (title, list, color) => {
        if (!list.length) return `<div style="margin-top:8px"><strong>${esc(title)}</strong>：0 个</div>`;
        const rows = rowsFor(list);
        return `
          <div style="margin-top:10px">
            <div style="font-weight:700;color:${color};margin-bottom:6px">${esc(title)}（${list.length}）</div>
            <div class="table-wrap" style="margin:6px 0 10px">
              <table class="data-table">
                <thead><tr>${headers.map((h) => `<th>${esc(h)}</th>`).join("")}</tr></thead>
                <tbody>${rows.map((r) => `<tr>${headers.map((_, ci) => {
                  const v = r[ci] || "";
                  if (ci === 0 && /^(https?:\/\/|data:image\/)/i.test(String(v))) {
                    const asin = String(r[1] || "").trim();
                    return `<td><a href="https://www.amazon.com/dp/${encodeURIComponent(asin)}" target="_blank" rel="noopener"><img src="${esc(v)}" alt="${esc(asin || "商品")}" loading="lazy" style="width:36px;height:36px;object-fit:cover;border-radius:6px;display:block" /></a></td>`;
                  }
                  return `<td>${esc(v)}</td>`;
                }).join("")}</tr>`).join("")}</tbody>
              </table>
            </div>
          </div>`;
      };
      const cov = moves.parentCoverage != null ? Math.round(moves.parentCoverage * 100) : null;
      return `
        <div class="card">
          <h2 style="margin:0"><i data-lucide="TrendingUp"></i>榜单异动（与上一期对比）
            <span class="tag ${typeLabel && typeLabel.includes("新品") ? "amber" : ""}">${esc(typeLabel || "")}</span>
            <span class="hint">按父ASIN匹配 · 父体覆盖 ${cov != null ? cov + "%" : "-"} · 上升/新进 · 下降 ≥20 位</span>
          </h2>
          ${cov != null && cov < 60 ? `<p class="hint" style="color:var(--down);margin:4px 0 0">这份榜单缺「父ASIN」列，只能按子体匹配：同一链接换了展示子体就会被误判成「新进 Top100」。点顶部「一键同步榜单数据」可自动补全该列，或先做父体匹配再分析。</p>` : ""}
          ${table("排名上升 ≥20 位", moves.rises, "var(--ok)")}
          ${table("新进 Top100", moves.newIn || [], "var(--ok)")}
          ${table("排名下降 ≥20 位", moves.drops, "var(--down)")}
        </div>`;
    },

    renderToolResult(fileName, catName, typeLabel, products, s, cols, moves) {
      return `
        <div class="card" data-tool-result-card="1">
          <h2 style="margin:0"><i data-lucide="BarChart3"></i>分析结果
            <span class="tag blue">${esc(this.displayCat(catName))}</span>
            <span class="tag ${typeLabel && typeLabel.includes("新品") ? "amber" : ""}">${esc(typeLabel || "热卖榜 BSR")}</span>
            <span class="tag">${esc(fileName)}</span>
          </h2>
          <div class="grid-4">
            <div class="stat-card accent"><div class="label">产品数</div><div class="value">${s.n}</div><div class="sub">${esc(typeLabel || "Top")} ${s.n}</div></div>
            <div class="stat-card"><div class="label">均价 / 中位数</div><div class="value">$${s.avgPrice != null ? fmtNum(s.avgPrice, 1) : "-"} / $${s.medianPrice != null ? fmtNum(s.medianPrice, 1) : "-"}</div><div class="sub">P25: $${s.p25 != null ? fmtNum(s.p25, 1) : "-"} · P75: $${s.p75 != null ? fmtNum(s.p75, 1) : "-"}</div></div>
            <div class="stat-card"><div class="label">平均评论 / 评分</div><div class="value">${s.avgReviews != null ? fmtNum(s.avgReviews, 0) : "-"} / ${s.avgRating != null ? s.avgRating.toFixed(2) : "-"}★</div><div class="sub">平均月销: ${s.avgSales != null ? fmtNum(s.avgSales, 0) : "-"}</div></div>
            <div class="stat-card warn"><div class="label">零评论占比</div><div class="value">${s.zeroReviewPct.toFixed(1)}%</div><div class="sub">${s.zeroReview} 款无评论</div></div>
          </div>
        </div>

        ${this.movesPanelHtml(moves, typeLabel)}

        <div class="grid-2">
          <div class="card">
            <h2><i data-lucide="Users"></i>市场格局与竞争</h2>
            <div class="metric-grid">
              <div class="metric"><div class="m-label">品牌数</div><div class="m-value">${s.brandCount}</div></div>
              <div class="metric"><div class="m-label">Top1 品牌</div><div class="m-value" style="font-size:15px">${esc(s.top1Brand)}</div><div class="m-sub">销量占比 ${s.top1Share.toFixed(1)}%</div></div>
              <div class="metric"><div class="m-label">Top5 销量占比</div><div class="m-value">${s.top5Share.toFixed(1)}%</div></div>
              <div class="metric"><div class="m-label">Top10 销量占比</div><div class="m-value">${s.top10Share.toFixed(1)}%</div></div>
              <div class="metric"><div class="m-label">平均上架</div><div class="m-value">${s.avgDays != null ? fmtNum(s.avgDays, 0) : "-"}天</div></div>
              <div class="metric"><div class="m-label">高销低评机会品</div><div class="m-value ${s.highSalesLowRev > 0 ? "" : ""}" style="color:${s.highSalesLowRev > 0 ? "var(--ok)" : "var(--muted)"}">${s.highSalesLowRev}</div><div class="m-sub">月销>300 且 评论<100</div></div>
            </div>
            <div style="margin-top:12px">
              <div style="font-size:13px;font-weight:600;margin-bottom:6px">品牌格局 Top10（按销量）</div>
              <div style="display:flex;flex-direction:column;gap:4px">
                ${s.topBrands.map(([b, cnt, sales], i) => {
                  const salesPct = s.totalSales ? ((sales || 0) / s.totalSales) * 100 : 0;
                  return `
                  <div style="display:flex;align-items:center;gap:8px">
                    <span style="width:16px;font-size:12px;color:var(--muted)">${i + 1}</span>
                    <span style="width:110px;font-size:12.5px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap">${esc(b)}</span>
                    <div class="progress" style="flex:1"><div style="width:${salesPct}%"></div></div>
                    <span style="font-size:12px;font-family:var(--font);font-variant-numeric:tabular-nums">${cnt}款 · ${fmtNum((sales || 0) / 30, 0)}日销 · ${salesPct.toFixed(1)}%</span>
                  </div>`;
                }).join("")}
              </div>
            </div>
          </div>

          <div>
            <div class="card">
              <h2><i data-lucide="Tag"></i>定价策略</h2>
              <div style="display:flex;flex-direction:column;gap:5px">
                ${s.priceBands.map((b) => `
                  <div style="display:flex;align-items:center;gap:8px">
                    <span style="width:52px;font-size:12px;color:var(--muted)">$${b.lo}-${b.hi === 100 ? "100+" : "$" + b.hi}</span>
                    <div class="progress" style="flex:1"><div style="width:${b.pct}%"></div></div>
                    <span style="font-size:12px;font-family:var(--font);font-variant-numeric:tabular-nums">${b.cnt} (${b.pct.toFixed(1)}%)</span>
                  </div>`).join("")}
              </div>
              <p class="hint" style="margin-top:10px">主流价格带 = 中位数 ± $5，可作为新品定价参考</p>
            </div>

            <div class="card">
              <h2><i data-lucide="Star"></i>评价健康度</h2>
              <div style="display:flex;flex-direction:column;gap:5px">
                ${s.reviewDist.map((b) => `
                  <div style="display:flex;align-items:center;gap:8px">
                    <span style="width:64px;font-size:12px;color:var(--muted)">${b.label}条</span>
                    <div class="progress" style="flex:1"><div style="width:${s.n ? (b.cnt / s.n) * 100 : 0}%"></div></div>
                    <span style="font-size:12px;font-family:var(--font);font-variant-numeric:tabular-nums">${b.cnt}</span>
                  </div>`).join("")}
              </div>
              <div class="metric-grid" style="margin-top:12px">
                <div class="metric"><div class="m-label">平均评分</div><div class="m-value">${s.avgRating != null ? s.avgRating.toFixed(2) + "★" : "-"}</div></div>
                <div class="metric"><div class="m-label">零评论产品</div><div class="m-value">${s.zeroReview}</div></div>
              </div>
            </div>
          </div>
        </div>

        <div class="card">
          <h2><i data-lucide="List"></i>产品明细（前 50 行）</h2>
          <div class="table-wrap">
            <table class="data-table">
              <thead><tr>
                <th>#</th><th>标题</th><th>品牌</th><th>价格</th><th>评论</th><th>评分</th><th>月销</th><th>上架天数</th>
              </tr></thead>
              <tbody>
                ${products.slice(0, 50).map((p, i) => `
                  <tr>
                    <td class="num">${i + 1}</td>
                    <td style="max-width:360px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap" title="${esc(p.title)}">${esc(p.title)}</td>
                    <td>${esc(p.brand)}</td>
                    <td class="num">${p.price != null ? "$" + fmtNum(p.price) : "-"}</td>
                    <td class="num">${p.reviews != null ? fmtNum(p.reviews, 0) : "-"}</td>
                    <td class="num">${p.rating != null ? p.rating.toFixed(1) : "-"}</td>
                    <td class="num">${p.monthSales != null ? fmtNum(p.monthSales, 0) : "-"}</td>
                    <td class="num">${p.days != null ? fmtNum(p.days, 0) : "-"}</td>
                  </tr>`).join("")}
              </tbody>
            </table>
          </div>
        </div>
      `;
    },
  };

  W.views.category = view;
  window.CategoryView = view; // 供 app.js 自定义导航项（榜单分析-其他）调用；注意 W 是 window.Workbench 对象，与其上的属性不同
})();
