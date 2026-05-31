import { FileBlob, SpreadsheetFile } from "@oai/artifact-tool";
import fs from "node:fs/promises";

const file = "outputs/meituan-starbucks-audit-20260510/meituan_starbucks_audit_report.xlsx";
const workbook = await SpreadsheetFile.importXlsx(await FileBlob.load(file));
await fs.mkdir("outputs/meituan-starbucks-audit-20260510/renders", { recursive: true });

for (const sheetName of ["执行摘要", "相似度对比", "URL汇总"]) {
  const blob = await workbook.render({ sheetName, range: "A1:M24", scale: 1 });
  console.log(`rendered ${sheetName}`, typeof blob, Object.keys(blob ?? {}));
}
