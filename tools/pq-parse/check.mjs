// Parse every .pq file with Microsoft's Power Query parser.
// Catches syntax errors (a missing comma, an unclosed bracket, a typo in "let ... in").
// It does not run the queries: the Check sheet in output/PowerQuery_Check.xlsx does that in Excel.
// Run: npm ci && npm run check   (or: node check.mjs <folder>)
import { readFileSync, readdirSync } from "node:fs";
import { join } from "node:path";
import * as PQP from "@microsoft/powerquery-parser";

const dir = process.argv[2] ?? "../../powerquery";
const files = readdirSync(dir).filter((f) => f.endsWith(".pq")).sort();
if (files.length === 0) {
  console.error(`no .pq files in ${dir}`);
  process.exit(1);
}
let failed = 0;
for (const f of files) {
  const result = await PQP.TaskUtils.tryLexParse(PQP.DefaultSettings, readFileSync(join(dir, f), "utf8"));
  if (PQP.TaskUtils.isParseStageOk(result)) {
    console.log(`ok    ${f}`);
  } else {
    failed++;
    console.log(`FAIL  ${f}: ${result.error?.message ?? "parse error"}`);
  }
}
console.log(failed ? `${failed} of ${files.length} files failed to parse` : `all ${files.length} files parse`);
process.exit(failed ? 1 : 0);
