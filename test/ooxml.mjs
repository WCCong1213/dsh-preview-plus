/**
 * Offline test for the OOXML reader in lib/client.js.
 *
 * The parser lives inside the browser bundle, so this harness slices the
 * marked CORE region out of lib/client.js and runs it in plain Node: the same
 * code the page runs, without jsdom, React, or the DSH runtime.
 *
 *   node test/ooxml.mjs [workbook] [dump.json]
 *
 * With no argument it builds a small workbook in memory (a stored-entry zip),
 * which exercises the central directory and the XML paths without needing a
 * real file. Pass a real .xlsm to check the parser against Excel's own output.
 */
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const here = path.dirname(fileURLToPath(import.meta.url));
const clientPath = path.join(here, '..', 'lib', 'client.js');

const source = fs.readFileSync(clientPath, 'utf8');
const begin = source.indexOf('// #region CORE-BEGIN');
const end = source.indexOf('// #endregion CORE-BEGIN');
if (begin < 0 || end < 0) throw new Error('CORE markers are missing from lib/client.js');
const region = source.slice(begin, end);
const core = new Function(`${region}\nreturn core;`)();

const results = [];
function check(name, ok, detail = '') {
	results.push({ name, ok });
	console.log(`${ok ? 'ok   ' : 'FAIL '} ${name}${detail === '' ? '' : ` — ${detail}`}`);
}

// ── a minimal workbook written by hand (stored entries, no compression) ──────
const ENCODER = new TextEncoder();

function storedZip(files) {
	const chunks = [];
	const central = [];
	let offset = 0;
	for (const [name, text] of Object.entries(files)) {
		const nameBytes = ENCODER.encode(name);
		const data = ENCODER.encode(text);
		const local = new Uint8Array(30 + nameBytes.length + data.length);
		const view = new DataView(local.buffer);
		view.setUint32(0, 0x04034b50, true);
		view.setUint16(4, 20, true);
		view.setUint16(8, 0, true);
		view.setUint32(18, data.length, true);
		view.setUint32(22, data.length, true);
		view.setUint16(26, nameBytes.length, true);
		local.set(nameBytes, 30);
		local.set(data, 30 + nameBytes.length);
		chunks.push(local);
		const header = new Uint8Array(46 + nameBytes.length);
		const headerView = new DataView(header.buffer);
		headerView.setUint32(0, 0x02014b50, true);
		headerView.setUint16(4, 20, true);
		headerView.setUint16(10, 0, true);
		headerView.setUint32(20, data.length, true);
		headerView.setUint32(24, data.length, true);
		headerView.setUint16(28, nameBytes.length, true);
		headerView.setUint32(42, offset, true);
		header.set(nameBytes, 46);
		central.push(header);
		offset += local.length;
	}
	const centralOffset = offset;
	let centralSize = 0;
	for (const header of central) {
		chunks.push(header);
		centralSize += header.length;
	}
	const eocd = new Uint8Array(22);
	const eocdView = new DataView(eocd.buffer);
	eocdView.setUint32(0, 0x06054b50, true);
	eocdView.setUint16(8, central.length, true);
	eocdView.setUint16(10, central.length, true);
	eocdView.setUint32(12, centralSize, true);
	eocdView.setUint32(16, centralOffset, true);
	chunks.push(eocd);
	return new Uint8Array(Buffer.concat(chunks));
}

const fixture = storedZip({
	'xl/workbook.xml': '<?xml version="1.0"?><workbook xmlns:r="r"><sheets><sheet name="底稿" sheetId="1" r:id="rId1"/><sheet name="空表" sheetId="2" r:id="rId2"/></sheets></workbook>',
	'xl/_rels/workbook.xml.rels': '<?xml version="1.0"?><Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Target="worksheets/sheet2.xml"/></Relationships>',
	'xl/sharedStrings.xml': '<?xml version="1.0"?><sst><si><t>科目</t></si><si><t>金额</t></si><si><t>合计 &amp; 备注</t></si></sst>',
	'xl/styles.xml': '<?xml version="1.0"?><styleSheet>'
		+ '<numFmts><numFmt numFmtId="164" formatCode="yyyy-mm-dd"/></numFmts>'
		+ '<fonts><font><sz val="11"/></font><font><b/><color rgb="FFC00000"/></font></fonts>'
		+ '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>'
		+ '<fill><patternFill patternType="solid"><fgColor rgb="FFFFF2CC"/></patternFill></fill></fills>'
		+ '<cellXfs><xf numFmtId="0" fontId="0" fillId="0"/><xf numFmtId="164" fontId="0" fillId="0"/>'
		+ '<xf numFmtId="10" fontId="0" fillId="0"/>'
		+ '<xf numFmtId="0" fontId="1" fillId="2"><alignment wrapText="1" horizontal="center"/></xf></cellXfs></styleSheet>',
	'xl/worksheets/sheet1.xml': '<?xml version="1.0"?><worksheet>'
		+ '<cols><col min="1" max="1" width="20.5" customWidth="1"/><col min="2" max="3" width="12"/></cols>'
		+ '<sheetData>'
		+ '<row r="1" ht="30" customHeight="1"><c r="A1" t="s" s="1"><v>0</v></c><c r="B1" t="s" s="1"><v>1</v></c></row>'
		+ '<row r="2"><c r="A2" t="inlineStr"><is><t>银行存款</t></is></c><c r="B2" s="3"><v>1234.5</v></c></row>'
		+ '<row r="3"><c r="A3"><v>0</v></c><c r="B3" s="1"><v>45000</v></c></row>'
		+ '<row r="4"><c r="B4" s="2"><v>0.256</v></c><c r="C4" t="s"><v>2</v></c></row>'
		+ '</sheetData>'
		+ '<mergeCells count="1"><mergeCell ref="A5:B5"/></mergeCells>'
		+ '</worksheet>',
	'xl/worksheets/sheet2.xml': '<?xml version="1.0"?><worksheet><sheetData/></worksheet>',
});

const book = await core.parseWorkbook(fixture);
check('two sheets declared and read', book.sheets.length === 2, JSON.stringify(book.sheets.map((sheet) => sheet.name)));
check('empty worksheet reports no rows', book.sheets[1].rows.length === 0);
const first = book.sheets[0];
check('sheet has four rows', first.rows.length === 4, String(first.rows.length));
const cellOf = (row, col) => first.rows.find((entry) => entry.r === row)?.cells.find((cell) => cell.c === col);
check('shared string resolves', cellOf(1, 0)?.v === '科目', JSON.stringify(cellOf(1, 0)));
check('bold style marks its cell', cellOf(2, 1)?.bold === true && cellOf(1, 0)?.bold === false);
check('inline string resolves', cellOf(2, 0)?.v === '银行存款', JSON.stringify(cellOf(2, 0)));
check('plain number keeps digits', cellOf(2, 1)?.v === '1234.5', JSON.stringify(cellOf(2, 1)));
check('percent format renders percent', cellOf(4, 1)?.v === '25.6%', JSON.stringify(cellOf(4, 1)));
check('date style renders ISO date', cellOf(3, 1)?.v === '2023-03-15', JSON.stringify(cellOf(3, 1)));
check('entity in shared string is unescaped', cellOf(4, 2)?.v === '合计 & 备注', JSON.stringify(cellOf(4, 2)));
check('row 3 zero is displayed, not dropped', cellOf(3, 0)?.v === '0', JSON.stringify(cellOf(3, 0)));
check('wrap, centre and fill come from the cell style',
	cellOf(2, 1)?.wrap === true && cellOf(2, 1)?.align === 'center' && cellOf(2, 1)?.fill === '#FFF2CC',
	JSON.stringify(cellOf(2, 1)));
check('font colour comes from the font table', cellOf(2, 1)?.color === '#C00000', String(cellOf(2, 1)?.color));
check('column widths come from <cols>',
	(first.colWidths.get(0) ?? 0) > 100 && (first.colWidths.get(1) ?? 0) === 89,
	JSON.stringify([...first.colWidths]));
check('row height comes from <row ht>', first.rowHeights.get(1) === 40, String(first.rowHeights.get(1)));
check('merged range is recorded',
	first.merges.length === 1 && first.merges[0].r1 === 5 && first.merges[0].c2 === 1,
	JSON.stringify(first.merges));

check('column labels', core.colLabel(0) === 'A' && core.colLabel(25) === 'Z' && core.colLabel(26) === 'AA' && core.colLabel(701) === 'ZZ',
	[0, 25, 26, 701].map(core.colLabel).join(','));
check('column index from reference', core.colIndexOf('A1') === 0 && core.colIndexOf('AB12') === 27, String(core.colIndexOf('AB12')));
check('zip sniff', core.sniffKind(fixture) === 'zip / OOXML', core.sniffKind(fixture));
check('hex preview has an offset column', core.hexPreview(new Uint8Array([0x50, 0x4b, 0x03, 0x04])).startsWith('000000  50 4b 03 04'));

const zip = await core.openZip(fixture);
check('archive lists every entry', zip.entries.length === 6, String(zip.entries.length));

// ── a real workbook, when one is given ──────────────────────────────────────
const workbookPath = process.argv[2];
if (workbookPath !== undefined) {
	const bytes = new Uint8Array(fs.readFileSync(workbookPath));
	const started = Date.now();
	const real = await core.parseWorkbook(bytes);
	const elapsed = Date.now() - started;
	check('real workbook parses', real.sheets.length > 0, `${real.sheets.length} sheets in ${elapsed} ms`);
	const filled = real.sheets.filter((sheet) => sheet.rows.length > 0);
	check('real workbook has data', filled.length > 0,
		filled.map((sheet) => `${sheet.name}:${sheet.rows.length} rows/${sheet.cols} cols`).join(' '));
	const dumpPath = process.argv[3];
	if (dumpPath !== undefined) {
		const dump = {
			source: workbookPath,
			sheets: real.sheets.map((sheet) => ({
				name: sheet.name,
				cols: sheet.cols,
				truncated: sheet.truncated,
				missing: sheet.missing === true,
				rows: sheet.rows.slice(0, 300).map((row) => [row.r, row.cells.map((cell) => [cell.c, cell.v])]),
			})),
		};
		fs.writeFileSync(dumpPath, JSON.stringify(dump, null, 1), 'utf8');
		console.log(`dump written: ${dumpPath}`);
	}
}

const failed = results.filter((entry) => !entry.ok);
console.log(`\n${results.length - failed.length}/${results.length} checks passed`);
if (failed.length > 0) process.exitCode = 1;
