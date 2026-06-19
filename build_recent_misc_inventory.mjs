import fs from "node:fs/promises";
import path from "node:path";
import { SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const sourceDir = "C:\\Users\\xingy\\Desktop\\最近杂事";
const outputDir = "C:\\Users\\xingy\\Desktop\\学习1\\outputs";
const outputPath = path.join(outputDir, "最近杂事分类整理清单.xlsx");

const extLabels = new Map([
  [".docx", "Word 文档"],
  [".doc", "Word 文档"],
  [".pptx", "PowerPoint 演示文稿"],
  [".ppt", "PowerPoint 演示文稿"],
  [".pdf", "PDF 文档"],
  [".png", "图片"],
  [".jpg", "图片"],
  [".jpeg", "图片"],
  [".xlsx", "Excel 表格"],
  [".xls", "Excel 表格"],
  [".csv", "CSV 数据"],
]);

function classify(name, ext, isFolder) {
  const text = name.toLowerCase();
  if (isFolder) return { category: "文件夹", topic: "待展开整理", action: "查看子文件夹内容" };
  if (/财务管理|银行|财富管理|yc/.test(name)) {
    const version = name.match(/6\.\d+/)?.[0] ?? "";
    return {
      category: "论文/研究材料",
      topic: version ? `YC 银行财富管理研究（${version} 版本）` : "YC 银行财富管理研究",
      action: ext === ".pdf" ? "作为定稿/导出版留存" : "按版本号归档，保留最新可编辑稿",
    };
  }
  if (/急危重症护理学|智慧平台|教学/.test(name)) {
    return { category: "教学材料", topic: "急危重症护理学教学应用", action: "归入教学课件/汇报材料" };
  }
  if (/学生|作业/.test(name)) {
    return { category: "学生资料", topic: "学生优秀作业", action: "归入学生作业案例" };
  }
  if (/情况说明/.test(name)) {
    return { category: "说明/行政文档", topic: "情况说明", action: "归入行政说明材料" };
  }
  if (/直播|台词/.test(name)) {
    return { category: "直播/宣传材料", topic: "直播台词", action: "归入直播脚本材料" };
  }
  if (/素材/.test(name)) {
    return { category: "素材资料", topic: "素材汇总", action: "按后续用途继续拆分" };
  }
  if (/框架/.test(name)) {
    return { category: "写作框架", topic: "框架草稿", action: "归入写作大纲/框架" };
  }
  if (/抄写/.test(name)) {
    return { category: "临时记录", topic: "抄写内容", action: "确认是否仍需保留" };
  }
  if ([".png", ".jpg", ".jpeg", ".webp", ".gif"].includes(ext) || /screenshot|截图|monica/.test(text)) {
    return { category: "图片/截图", topic: "图片或截图", action: "按用途命名后归档" };
  }
  return { category: "其他", topic: "待人工确认", action: "打开确认内容后再分类" };
}

function formatBytes(bytes) {
  if (bytes == null) return "";
  const units = ["B", "KB", "MB", "GB"];
  let value = bytes;
  let index = 0;
  while (value >= 1024 && index < units.length - 1) {
    value /= 1024;
    index += 1;
  }
  return `${value.toFixed(index === 0 ? 0 : 2)} ${units[index]}`;
}

async function walk(dir, root = dir) {
  const entries = await fs.readdir(dir, { withFileTypes: true });
  const rows = [];
  for (const entry of entries) {
    const fullPath = path.join(dir, entry.name);
    const stats = await fs.stat(fullPath);
    const isFolder = entry.isDirectory();
    const ext = isFolder ? "" : path.extname(entry.name).toLowerCase();
    rows.push({
      fullPath,
      relativePath: path.relative(root, fullPath) || entry.name,
      name: entry.name,
      ext,
      isFolder,
      size: isFolder ? null : stats.size,
      modified: stats.mtime,
      created: stats.birthtime,
      ...classify(entry.name, ext, isFolder),
    });
    if (isFolder) rows.push(...await walk(fullPath, root));
  }
  return rows;
}

const rows = (await walk(sourceDir)).sort((a, b) =>
  a.category.localeCompare(b.category, "zh-Hans-CN") || a.name.localeCompare(b.name, "zh-Hans-CN"),
);

const summary = new Map();
for (const row of rows) {
  const current = summary.get(row.category) ?? { count: 0, size: 0 };
  current.count += 1;
  current.size += row.size ?? 0;
  summary.set(row.category, current);
}

const workbook = Workbook.create();
const overview = workbook.worksheets.add("总览");
const list = workbook.worksheets.add("分类清单");
const summarySheet = workbook.worksheets.add("分类汇总");

overview.showGridLines = false;
list.showGridLines = false;
summarySheet.showGridLines = false;

const totalSize = rows.reduce((sum, row) => sum + (row.size ?? 0), 0);
overview.getRange("A1:F1").merge();
overview.getRange("A1").values = [["最近杂事分类整理清单"]];
overview.getRange("A1").format = {
  fill: "#1F4E79",
  font: { bold: true, color: "#FFFFFF", size: 16 },
};
overview.getRange("A3:B7").values = [
  ["来源文件夹", sourceDir],
  ["扫描文件数", rows.length],
  ["分类数量", summary.size],
  ["总大小", formatBytes(totalSize)],
  ["生成时间", new Date()],
];
overview.getRange("A3:A7").format = {
  fill: "#EAF2F8",
  font: { bold: true, color: "#1F4E79" },
};
overview.getRange("B3:B7").format = { wrapText: true };
overview.getRange("B4:B5").format.numberFormat = "0";
overview.getRange("B7").setNumberFormat("yyyy-mm-dd hh:mm");
overview.getRange("A9:D9").values = [["建议整理方向", "说明", "涉及分类", "优先级"]];
overview.getRange("A10:D13").values = [
  ["论文版本归档", "同一论文有多个日期版本，建议保留最新 docx 与对应 pdf，旧版移入历史版本。", "论文/研究材料", "高"],
  ["教学与学生材料分组", "课件、学生作业、教学应用材料可放在同一教学主题目录下。", "教学材料、学生资料", "中"],
  ["临时文档复核", "抄写、素材、框架等文件名偏泛，建议打开确认用途后再命名。", "临时记录、素材资料、写作框架", "中"],
  ["图片重命名", "截图文件名可补充用途，避免之后只靠日期识别。", "图片/截图", "低"],
];
overview.getRange("A9:D9").format = {
  fill: "#385723",
  font: { bold: true, color: "#FFFFFF" },
};
overview.getRange("A10:D13").format = { wrapText: true };

const headers = ["序号", "分类", "主题/项目", "文件名", "文件类型", "大小", "修改时间", "相对路径", "建议处理", "完整路径"];
list.getRange("A1:J1").values = [headers];
list.getRange("A1:J1").format = {
  fill: "#1F4E79",
  font: { bold: true, color: "#FFFFFF" },
};
const data = rows.map((row, index) => [
  index + 1,
  row.category,
  row.topic,
  row.name,
  row.isFolder ? "文件夹" : (extLabels.get(row.ext) ?? (row.ext ? row.ext.replace(".", "").toUpperCase() : "未知")),
  row.size == null ? "" : row.size,
  row.modified,
  row.relativePath,
  row.action,
  row.fullPath,
]);
if (data.length) {
  list.getRangeByIndexes(1, 0, data.length, headers.length).values = data;
}
const lastRow = Math.max(2, data.length + 1);
list.tables.add(`A1:J${lastRow}`, true, "InventoryTable");
list.getRange(`F2:F${lastRow}`).format.numberFormat = "#,##0";
list.getRange(`G2:G${lastRow}`).setNumberFormat("yyyy-mm-dd hh:mm");
list.getRange(`A1:J${lastRow}`).format = { wrapText: true, verticalAlignment: "top" };
list.freezePanes.freezeRows(1);

const summaryRows = [...summary.entries()]
  .sort((a, b) => b[1].count - a[1].count)
  .map(([category, item]) => [category, item.count, item.size, formatBytes(item.size)]);
summarySheet.getRange("A1:D1").values = [["分类", "数量", "字节大小", "可读大小"]];
if (summaryRows.length) {
  summarySheet.getRangeByIndexes(1, 0, summaryRows.length, 4).values = summaryRows;
}
const summaryLastRow = Math.max(2, summaryRows.length + 1);
summarySheet.tables.add(`A1:D${summaryLastRow}`, true, "SummaryTable");
summarySheet.getRange(`C2:C${summaryLastRow}`).format.numberFormat = "#,##0";
summarySheet.getRange("A1:D1").format = {
  fill: "#385723",
  font: { bold: true, color: "#FFFFFF" },
};

for (const [sheet, widths] of [
  [overview, [140, 520, 180, 100, 100, 100]],
  [list, [55, 120, 220, 330, 130, 95, 150, 260, 260, 540]],
  [summarySheet, [160, 80, 120, 100]],
]) {
  widths.forEach((width, index) => {
    sheet.getRangeByIndexes(0, index, 1, 1).format.columnWidthPx = width;
  });
}

for (const sheetName of ["总览", "分类清单", "分类汇总"]) {
  const preview = await workbook.render({ sheetName, autoCrop: "all", scale: 1, format: "png" });
  await fs.writeFile(path.join(outputDir, `最近杂事-${sheetName}-预览.png`), new Uint8Array(await preview.arrayBuffer()));
}

const errors = await workbook.inspect({
  kind: "match",
  searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
  options: { useRegex: true, maxResults: 50 },
  summary: "formula error scan",
});
console.log(errors.ndjson);

await fs.mkdir(outputDir, { recursive: true });
const xlsx = await SpreadsheetFile.exportXlsx(workbook);
await xlsx.save(outputPath);
console.log(outputPath);
