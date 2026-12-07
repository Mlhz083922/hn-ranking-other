#!/usr/bin/env node
/**
 * 预解析榜单 Excel → 紧凑 JSON.gz
 *
 * 关键优化：卖家精灵导出的 xlsx 里「图片」列是 base64 内嵌图（每文件 ~600KB），
 * 但前端用的是「商品主图」列的 URL，base64 从未被使用。
 * 这里用浏览器原生 XlsxReader 解析后，丢弃所有 data:image 单元格，
 * 只保留真正需要的数据 → 每文件从 ~762KB 降到 ~170KB，gzip 后更小。
 *
 * 前端 shim 覆盖 XlsxReader.readFile 直接读这些 JSON.gz，
 * 因此不再下载原始 xlsx，也省掉浏览器端解压/解析（低端电脑更快）。
 */
import { promises as fs } from "node:fs";
import path from "node:path";
import { gzipSync } from "node:zlib";
import { fileURLToPath, pathToFileURL } from "node:url";

const root = path.dirname(fileURLToPath(import.meta.url));
const workbenchDir = process.env.RANKING_WORKBENCH_DIR || "/Users/yang/amazon-workbench/app";
const rawDir = process.env.RANKING_OTHER_RAW_DIR || "/Users/yang/amazon-workbench/data/榜单Data/Raw-其他";
const outputDir = process.env.RANKING_OTHER_OUTPUT_DIR || "/Users/yang/amazon-workbench/data/榜单Data/Output-其他";
const siteDataDir = path.join(root, "docs", "data");
const parquetDir = path.join(siteDataDir, "parsed");

await fs.mkdir(parquetDir, { recursive: true });

// 动态 import 工作台的 playwright（在 app/node_modules 下）
const { chromium } = await import(pathToFileURL(path.join(workbenchDir, "node_modules", "playwright", "index.mjs")).href);

const browser = await chromium.launch({ headless: true });
const page = await browser.newPage();

// 注入 XlsxReader（浏览器原生实现），提供 parse 方法
const readerSrc = await fs.readFile(path.join(workbenchDir, "public", "modules", "xlsx-reader.js"), "utf8");
await page.setContent("<!doctype html><html><body></body></html>");
await page.addScriptTag({ content: readerSrc });
// jszip 是 XlsxReader.readFile 的依赖
const jszipSrc = await fs.readFile(path.join(workbenchDir, "public", "vendor", "jszip.min.js"), "utf8");
await page.addScriptTag({ content: jszipSrc });

async function parseOne(absPath) {
  const buf = await fs.readFile(absPath);
  const b64 = buf.toString("base64");
  return await page.evaluate(async ({ b64, name }) => {
    const bin = atob(b64);
    const u8 = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) u8[i] = bin.charCodeAt(i);
    const parsed = await window.XlsxReader.readFile({ name, arrayBuffer: u8.buffer });
    const sheets = parsed.sheets.map((s) => ({
      name: s.name,
      rows: s.rows.map((row) => Array.from(row || []).map((cell) =>
        typeof cell === "string" && cell.startsWith("data:image") ? "" : cell)),
    }));
    return { name: parsed.file.name, size: parsed.file.size, sheets };
  }, { b64, name: path.basename(absPath) });
}

// 收集所有需要预解析的 xlsx
const jobs = [];
if (await fs.stat(rawDir).catch(() => null)) {
  for (const cat of await fs.readdir(rawDir)) {
    const catDir = path.join(rawDir, cat);
    if (!(await fs.stat(catDir).catch(() => null))?.isDirectory()) continue;
    for (const f of await fs.readdir(catDir)) {
      if (!/\.(xlsx|csv)$/i.test(f) || f.startsWith(".")) continue;
      jobs.push({ key: `raw/${cat}/${f}`, abs: path.join(catDir, f) });
    }
  }
}
if (await fs.stat(outputDir).catch(() => null)) {
  for (const f of await fs.readdir(outputDir)) {
    if (!/\.(xlsx|csv)$/i.test(f) || f.startsWith(".")) continue;
    jobs.push({ key: `reports/${f}`, abs: path.join(outputDir, f) });
  }
}

let saved = 0;
let totalOrig = 0;
let totalParsed = 0;
for (const job of jobs) {
  try {
    const parsed = await parseOne(job.abs);
    const json = JSON.stringify(parsed);
    const gz = gzipSync(Buffer.from(json, "utf8"));
    const outPath = path.join(parquetDir, job.key + ".json.gz");
    await fs.mkdir(path.dirname(outPath), { recursive: true });
    await fs.writeFile(outPath, gz);
    const orig = (await fs.stat(job.abs)).size;
    totalOrig += orig;
    totalParsed += gz.length;
    saved++;
    console.log(`[parse] ${job.key}: ${Math.round(orig/1024)}KB → ${Math.round(gz.length/1024)}KB`);
  } catch (e) {
    console.warn(`[WARN] 解析失败 ${job.key}: ${e.message}`);
  }
}

await browser.close();
console.log(`[parse] 完成 ${saved}/${jobs.length}，总 ${Math.round(totalOrig/1024)}KB → ${Math.round(totalParsed/1024)}KB（省 ${Math.round((1-totalParsed/totalOrig)*100)}%）`);
