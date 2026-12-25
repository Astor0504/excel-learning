// 上線前檢查：node scripts/check_js.mjs
// 1. 所有前端 .js 沒有語法錯誤（少一個引號，整課的練習就會不見）
// 2. 每一課都有資料檔，而且真的載得進來
import { readdirSync, readFileSync } from 'node:fs';
import { spawnSync } from 'node:child_process';
import { dirname, join } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

const root = join(dirname(fileURLToPath(import.meta.url)), '..');
const js = dir => readdirSync(join(root, dir)).filter(f => f.endsWith('.js')).map(f => join(root, dir, f));
const bad = [];
for (const f of [...js('.'), ...js('lesson-data'), ...js('en')]) {
  // 直接 node --check 檔名.js 會把有 import／export 的壞檔放過，要指定當模組檢查
  const r = spawnSync(process.execPath, ['--input-type=module', '--check'], { input: readFileSync(f), encoding: 'utf8' });
  if (r.status) bad.push(`${f.slice(root.length)} ${r.stderr.split('\n').slice(0, 3).join('\n')}`);
}
const lessons = readdirSync(join(root, 'lessons')).filter(f => /^P\d-\d{2}\.html$/.test(f)).map(f => f.slice(0, -5));
for (const slug of lessons) {
  try {
    const m = await import(pathToFileURL(join(root, 'lesson-data', slug + '.js')));
    if (!('CONTENT' in m) || !Array.isArray(m.DEMOS)) bad.push(`${slug}：資料檔少了 CONTENT 或 DEMOS`);
  } catch (e) { bad.push(`${slug}：${e.message.split('\n')[0]}`); }
}
console.log(bad.length ? `有 ${bad.length} 個問題，先不要上線：\n${bad.join('\n')}` : `通過：${lessons.length} 課的資料檔都載得進來`);
process.exit(bad.length ? 1 : 0);
