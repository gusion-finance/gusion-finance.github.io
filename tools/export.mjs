// 每週備份用：把 Supabase 匯出的 fp_clients 資料列（JSON 陣列）轉成與後台相同格式的 Excel。
// 用法：node tools/export.mjs rows.json 輸出.xlsx
import fs from 'node:fs';
import path from 'node:path';
import XLSX from 'xlsx';
const [,, inFile, outFile] = process.argv;
const html = fs.readFileSync(path.join(path.dirname(new URL(import.meta.url).pathname), '..', 'index.html'), 'utf8');
const code = html.slice(html.indexOf('const STAT='), html.indexOf('/* ====== 共用：表單元件'));
globalThis.window = {}; globalThis.localStorage = { getItem: () => null, setItem() {}, removeItem() {} };
globalThis.document = { querySelector: () => null };
const rowsIn = JSON.parse(fs.readFileSync(inFile, 'utf8'));
const run = new Function('rowsIn', code + `
mode='admin';
const all=rowsIn.map(x=>({id:x.id,status:x.status,next:x.next_date||'',tags:x.tags||'',note:x.note||'',created:Date.parse(x.created_at),updated:Date.parse(x.updated_at),f:(x.data&&x.data.f)||{},goals:(x.data&&x.data.goals)||[],hist:x.hist||[],source:x.source})).sort((a,b)=>b.updated-a.updated);
return xlsxRows(all);`);
const { sum, goals, hist, raw } = run(rowsIn);
const wb = XLSX.utils.book_new();
const add = (rows, name) => { const ws = XLSX.utils.json_to_sheet(rows.length ? rows : [{ '說明': '目前沒有資料' }]); XLSX.utils.book_append_sheet(wb, ws, name); };
add(sum, '客戶總表'); add(goals, '財務目標'); add(hist, '追蹤紀錄'); add(raw, '原始填寫');
XLSX.writeFile(wb, outFile);
console.log(`已輸出 ${sum.length} 位客戶 → ${outFile}`);
