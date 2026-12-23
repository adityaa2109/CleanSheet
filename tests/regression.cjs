// Run from the project root with "node --test tests/regression.cjs" (Node 20+).
const { test } = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
globalThis.Papa = require("../vendor/papaparse-5.5.3.min.js");
globalThis.XLSX = require("../vendor/xlsx-0.20.3.full.min.js");
const core = require("../data.js");
const csv = text => core.readCsv(Buffer.from(text)).table;
const file = name => fs.readFileSync(path.join(__dirname, "..", name), "utf8");
const sample = file("sample-messy.csv");

test("offline sample equals the file and keeps its text", () => {
  assert.equal(file("script.js").split(String.fromCharCode(96))[1], sample);
  const data = csv(sample);
  assert.equal(data.rows.length, 8);
  assert.equal(data.headers.length, 8);
  assert.equal(data.rows[0][0], "00017");
  assert.equal(data.rows[0][3], "नाशिक");
  assert.equal(data.rows[3][7], "नमस्ते, दुनिया");
  assert.equal(data.rows[6][7], "First line\nSecond line");
});

test("comma, semicolon and tab CSV with escaped quotes, newlines and uneven widths", () => {
  for (const sep of [",", ";", "\t"]) {
    const data = csv('\uFEFFa' + sep + 'b\r\n"001"' + sep + '"a, ""b""\nline"' + sep + 'extra\r\n02\r\n\r\n');
    assert.deepEqual(data.headers, ["a", "b", ""]);
    assert.deepEqual(data.rows, [["001", 'a, "b"\nline', "extra"], ["02","",""], ["","",""]]);
  }
  assert.deepEqual(csv("a\n0\n").rows, [["0"]]);
});

test("bad input is rejected or flagged", () => {
  assert.throws(() => csv("   "), /empty/);
  assert.throws(() => csv("heading,only\n"), /header/);
  assert.throws(() => csv('a,b\n"unterminated,b'), /quotes/);
  assert.throws(() => csv("a,b\n\0,1"), /UTF-8/);
  assert.ok(core.readCsv(Uint8Array.of(97,10,255)).warnings.length);
  assert.throws(() => core.sheetNames(Uint8Array.of(80,75,3,4)), /damaged/);
  assert.throws(() => core.sheetNames(Uint8Array.of(208,207,17,224,161,177,26,225)), /protected/);
});

test("whitespace, case-sensitive duplicates and empty records", () => {
  const initial = csv(' h ,,,n\n" a  b \n  x  ",,,1\nA,,,2\nA,,,2\na,,,2\n,,,\n,,3,');
  const first = core.trim(initial).table;
  assert.equal(first.rows[0][0], "a b\nx");
  assert.equal(first.headers[0], "h");
  assert.equal(core.trim(first).changed, false);
  const next = core.duplicates(first).table;
  assert.equal(next.rows.length, 5);
  assert.equal(core.duplicates(next).changed, false);
  const final = core.empty(next).table;
  assert.deepEqual(final.headers, ["h","","n"]);
  assert.deepEqual(final.rows, [["a b\nx","","1"],["A","","2"],["a","","2"],["","3",""]]);
  assert.equal(initial.rows.length, 6);
  assert.equal(core.empty(final).changed, false);
});

test("unique Unicode headers, including suffix collisions", () => {
  const table = csv(", Name,NAME,name_2,नाव,नाव,!!!\na,b,c,d,e,f,g");
  const next = core.names(table).table;
  assert.deepEqual(next.headers, ["column_1","name","name_2","name_2_2","नाव","नाव_2","column_7"]);
  assert.equal(core.names(next).changed, false);
});

test("date choice is mandatory only for ambiguous selected values", () => {
  const table = csv("code,date\n03/04/2026,03/04/2026\n2,31/01/2026\n3,12/25/2026\n4,2024-02-29\n5,29/2/1900\n6,31/02/2026\n7,");
  assert.throws(() => core.dates(table,[1]), /day-first/);
  assert.equal(core.dates(table,[1],"month").table.rows[0][1],"2026-03-04");
  const next = core.dates(table,[1],"day");
  assert.deepEqual(next.table.rows[0], ["03/04/2026","2026-04-03"]);
  assert.deepEqual(next.table.rows.map(row => row[1]), ["2026-04-03","2026-01-31","2026-12-25","2024-02-29","29/2/1900","31/02/2026",""]);
  assert.deepEqual(next.invalid,[6,7]);
  assert.equal(core.dates(next.table,[1]).changed,false);
});

test("undo skips no-ops, shares rows, and reset survives the history limit", () => {
  const source = csv(sample);
  const state = core.session(source);
  for (const action of ["trim","trim","duplicates","empty","names"]) state.apply(core[action](state.table));
  assert.deepEqual([state.table.rows.length,state.table.headers.length],[6,7]);
  for (let n=0; n<4; n++) state.undo();
  assert.equal(state.table,source);
  assert.equal(state.canUndo,false);
  for (let n=0; n<10; n++) state.apply({changed:true,table:{...source, headers:[String(n)]}});
  for (let n=0; n<8; n++) state.undo();
  assert.equal(state.canUndo,false);
  state.reset();
  assert.equal(state.table,source);
  assert.equal(core.names(source).table.rows,source.rows);
});

test("CSV includes a BOM and keeps formula-like values safe in headers and rows", () => {
  const data = core.csvOutput(csv("=code,amount\n0001,-5.25\n +SUM(1),+1.23e5"));
  assert.equal(data.protectedCount,2);
  assert.equal(data.data.charCodeAt(0),65279);
  assert.deepEqual(csv(data.data).rows,[["0001","-5.25"],["' +SUM(1)","+1.23e5"]]);
  assert.equal(csv(data.data).headers[0],"'=code");
  for (const text of ["=9","+SUM(1)","-1+5","  @name","\t5","\rX","\nY","＝2+3"]) {
    assert.equal(core.protectCsv(text), "'" + text);
  }
  for (const text of ["0","-3.4","0123","-4E-5","+7","नाशिक"]) assert.equal(core.protectCsv(text),text);
});

test("Excel export reopens with literal text, multiline data, one sheet and no formulas", () => {
  const source = csv(sample);
  const bytes = new Uint8Array(core.xlsxOutput(source));
  assert.deepEqual(core.sheetNames(bytes),["Cleaned"]);
  assert.deepEqual(core.readSheet(bytes,0).table.rows,source.rows);
  const cell = XLSX.read(bytes).Sheets.Cleaned.H7;
  assert.equal(cell.f,undefined);
  assert.equal(cell.v,"=2+3");
  assert.equal(cell.t,"s");
  assert.throws(() => core.xlsxOutput(csv("a\n"+"X".repeat(32768))),/32,767/);
});

test("sheet choice, masked IDs, dates, saved results and formulas without a result", () => {
  const utils = XLSX.utils;
  const book = utils.book_new();
  const one = utils.aoa_to_sheet([["code","","date","formula"],[42,"",45351,5],[43,"",45292,0]]);
  one.A2.z = "00000";
  one.C2.z = one.C3.z = "dd/mm/yyyy";
  one.D2.f = "2+3";
  one.D3 = {t:"n", f:"2+5"};
  utils.book_append_sheet(book,one,"Orders");
  utils.book_append_sheet(book,utils.aoa_to_sheet([["name"],["Nashik"]]),"Stock");
  const bytes = XLSX.write(book,{type:"buffer",bookType:"xlsx"});
  assert.deepEqual(core.sheetNames(bytes),["Orders","Stock"]);
  const table = core.empty(core.readSheet(bytes,0).table).table;
  assert.deepEqual(core.dates(table,[1]).table.rows,[["00042","2024-02-29","5"],["43","2024-01-01","=2+5"]]);
  assert.equal(core.readSheet(bytes,1).table.rows[0][0],"Nashik");
});

test("50,000 rows at the limit, no silent truncation", () => {
  const data = csv("code,city\n" + "0001,Nashik\n".repeat(50000));
  assert.equal(data.rows.length,50000);
  assert.equal(core.duplicates(data).table.rows.length,1);
  assert.throws(() => csv("header\n" + "a\n".repeat(50001)), /too large/);
  assert.throws(() => csv("a,".repeat(200) + "b\n1"),/too large/);
  assert.throws(() => csv("a,".repeat(99)+"z\n"+("b,".repeat(99)+"q\n").repeat(5000)),/too large/);
});

test("missing libraries show recovery steps", () => {
  const savedPapa = global.Papa, savedExcel = global.XLSX;
  try {
    delete global.Papa; delete global.XLSX;
    assert.throws(() => csv(sample),/Papa Parse could not load/);
    assert.throws(() => core.xlsxOutput({}),/SheetJS could not load/);
  } finally { global.Papa = savedPapa; global.XLSX = savedExcel; }
});

test("Excel General preserves stored digits when display text would be rounded", () => {
  const book = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet([["ID"],[9876543210123],[999999999999999],["00000001"]]));
  const bytes = XLSX.write(book, {type:"buffer", bookType:"xlsx"});
  assert.deepEqual(core.readSheet(bytes,0).table.rows, [["9876543210123"],["999999999999999"],["00000001"]]);
});

test("10 MB CSV with 50,000 data rows retains the final record", () => {
  const large = "id,name\n" + ("0001," + "a".repeat(194) + "\n").repeat(49999) + "0002," + "b".repeat(187);
  assert.equal(large.length, core.limits.bytes);
  const table = csv(large);
  assert.equal(table.rows.length,50000);
  assert.equal(table.rows.at(-1)[0],"0002");
});

test("Quick clean matches the sample preview and undoes in one step", () => {
  const original = csv(sample);
  const state = core.session(original);
  const change = core.quick(original);
  assert.deepEqual([change.trimmed, change.repeated, change.removedRows, change.removedColumns], [5,1,1,1]);
  state.apply(change);
  assert.deepEqual([state.table.rows.length, state.table.headers.length], [6,7]);
  assert.deepEqual(state.table.headers.slice(1,5), ["Full Name","City","City","Join Date"]);
  assert.deepEqual(state.table.rows[0].slice(0,5), ["00017","Anaya Joshi","Nashik","नाशिक","31/01/2026"]);
  assert.equal(state.table.rows[1][4],"03/04/2026");
  assert.equal(state.table.rows.at(-1).at(-1), "Call later");
  assert.equal(core.quick(state.table).changed, false);
  state.apply(core.quick(state.table));
  state.undo();
  assert.equal(state.canUndo, false);
  assert.equal(state.table, original);
  assert.deepEqual(state.table, csv(sample));
});

test("Quick clean keeps the first match after trimming and aligns Excel dates", () => {
  const sheet = csv('ID, ,Date,Named\n 01,,02/03/2026,\n01,,02/03/2026,\n , , , \n,,,\n02,,03/04/2026,');
  sheet.dates = [{2:"2026-03-02"},{2:"2026-03-02"},null,null,{2:"2026-04-03"}];
  const change = core.quick(sheet);
  assert.deepEqual([change.repeated,change.removedRows,change.removedColumns],[1,2,1]);
  assert.deepEqual(change.table.headers,["ID","Date","Named"]);
  assert.deepEqual(core.dates(change.table,[1]).table.rows,[["01","2026-03-02",""],["02","2026-04-03",""]]);
  const noChange = core.quick(change.table);
  assert.equal(noChange.table, change.table);
  assert.equal(noChange.changed, false);
});

test("an all-whitespace sheet cannot turn into a zero-column export", () => {
  const source = csv(" , \n , ");
  assert.throws(() => core.quick(source), /blank/);
  assert.deepEqual(source.headers, [" "," "]);
  assert.deepEqual(source.rows, [[" "," "]]);
});
