# 榜单分析 · 其他品类（团队只读站）

把 `docs/` 目录发布到 GitHub Pages，供团队只读查看「榜单分析-其他」的周度榜单（BSR / NEW Top100）与汇总分析报告。

- 数据源：本机亚马逊运营工作台（8767）的「榜单分析-其他」
  - `/Users/yang/amazon-workbench/data/榜单Data/Raw-其他`
  - `/Users/yang/amazon-workbench/data/榜单Data/Output-其他`
- 只读站网址：https://mlhz083922.github.io/hn-ranking-other/
- 访问密码：`HN2026`（与 US / EU 团队站一致，24 小时内免重复验证）

## 首次启用（一次性）

1. 仓库 Settings → Pages，Source 选 **Deploy from a branch**，分支 `main`，目录 `/docs`。
2. 推送凭据：把 GitHub Token 写入 `~/.config/hn-ranking-other/github-credentials`：

   ```
   https://Mlhz083922:<你的TOKEN>@github.com
   ```

## 更新数据快照

工作台「榜单分析-其他」页顶部「更新团队链接」按钮会一键完成：构建 → 提交 → 推送。手动执行：

```bash
node build-readonly.mjs
git add -A
git commit -m "update ranking read-only snapshot"
git push origin main
```

GitHub Pages 自动重建，1-3 分钟后网址不变即可见最新数据。

## 说明

- 只读版复用工作台原生前端，保留「子类目榜单 / 汇总报告 / 跨期对比」三个查看功能。
- 页面顶部「刷新」按钮只重新读取已打包的静态数据源并更新视图，**不会修改数据源内容、也不会发布**；要更新站点数据需在工作台执行构建/推送。
- 上传、新建品类、同步、分析工具、导出等写操作在只读版被禁用。
- 数据在公开仓库中，请勿放置未公开的敏感经营数据。
