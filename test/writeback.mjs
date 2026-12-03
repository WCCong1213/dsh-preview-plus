/**
 * Round-trip test for lib/xlsx-write.js.
 *
 * Copies a real workbook, edits a few cells through the same code path the save
 * route uses, writes the result to a NEW file (the original is never touched),
 * then re-reads it with lib/xlsx-write.js and prints what changed so
 * test/verify_writeback.py can check it against openpyxl.
 *
 *   node test/writeback.mjs "<workbook.xlsm>" "<out-dir>"
 */
import fs from 'node:fs'
import path from 'node:path'
import crypto from 'node:crypto'
import { fileURLToPath } from 'node:url'
import { applyEdits, readArchive, readEntry, serialOfDate } from '../lib/xlsx-write.js'

const here = path.dirname(fileURLToPath(import.meta.url))
const results = []
function check(name, ok, detail = '') {
	results.push({ name, ok })
	console.log(`${ok ? 'ok   ' : 'FAIL '} ${name}${detail === '' ? '' : ` — ${detail}`}`)
}

const source = process.argv[2]
	?? 'F:/1 工作/2627财年/豪能股份/5、综合类/风险评估-成果包-豪能股份/E1006-JC-其他项目检查程序-2026-成都豪能.xlsm'
const outDir = process.argv[3] ?? path.join(import.meta.dirname, '_out')
fs.mkdirSync(outDir, { recursive: true })

const original = fs.readFileSync(source)
const originalHash = crypto.createHash('sha256').update(original).digest('hex')
const sheetsBefore = readArchive(original).map((entry) => entry.name).sort()
check('package opened', sheetsBefore.length > 0, `${sheetsBefore.length} entries`)
check('source carries drawings and images to preserve',
	sheetsBefore.includes('xl/drawings/drawing1.xml') && sheetsBefore.includes('xl/media/image1.png'))
const sheetName = process.argv[4] ?? 'FPYSTDLY-JC001'

const dateText = '2026-12-31'
const serial = serialOfDate(dateText)
check('date converts to an Excel serial', serial !== undefined && serial > 46000, String(serial))

const edits = [
	{ sheet: sheetName, r: 3, c: 3, kind: 'text', value: '魏成聪（面板改）' },
	{ sheet: sheetName, r: 4, c: 3, kind: 'number', value: '123456.78' },
	{ sheet: sheetName, r: 4, c: 5, kind: 'number', value: String(serial) },
	{ sheet: sheetName, r: 16, c: 1, kind: 'text', value: '面板新增的一行说明 & <测试>' },
]
const { buffer, changed } = applyEdits(original, edits)
check('edits applied', changed === edits.length, `${changed} cells`)

const target = path.join(outDir, path.basename(source).replace(/\.xlsm$/i, '-edited.xlsm'))
fs.writeFileSync(target, buffer)
check('written file is non-empty', fs.statSync(target).size > 1000, `${fs.statSync(target).size} bytes`)
check('source left untouched', crypto.createHash('sha256').update(fs.readFileSync(source)).digest('hex') === originalHash)

const after = readArchive(buffer)
check('every archive entry survived', after.length === sheetsBefore.length, `${after.length} vs ${sheetsBefore.length}`)
check('media and drawing parts copied bit-for-bit', (() => {
	const before = readArchive(original)
	const now = readArchive(buffer)
	return ['xl/media/image1.png', 'xl/drawings/drawing1.xml', 'xl/comments1.xml', 'xl/styles.xml'].every((name) => {
		const source = before.find((entry) => entry.name === name)
		const copy = now.find((entry) => entry.name === name)
		return source !== undefined && copy !== undefined && Buffer.compare(source.raw, copy.raw) === 0
	})
})())
const untouched = after.filter((entry) => !entry.name.startsWith('xl/worksheets/sheet') && entry.name !== 'xl/workbook.xml')
check('untouched entries keep their compressed bytes', untouched.every((entry) => {
	const before = readArchive(original).find((candidate) => candidate.name === entry.name)
	return before !== undefined && Buffer.compare(before.raw, entry.raw) === 0
}))
check('workbook.xml asks for recalculation', readEntry(after.find((entry) => entry.name === 'xl/workbook.xml')).toString('utf8').includes('fullCalcOnLoad="1"'))

// The writer must refuse a formula cell rather than drop its formula.
let refused = false
try {
	const workbook = readArchive(original)
	const parts = readEntry(workbook.find((entry) => entry.name === 'xl/worksheets/sheet1.xml')).toString('utf8')
	if (/<f\b/.test(parts)) {
		applyEdits(original, [{ sheet: sheetName, r: 1, c: 0, kind: 'text', value: 'x' }])
	}
} catch (error) {
	refused = /公式|formula/.test(String(error.message))
}
console.log(`formula guard exercised: ${refused ? 'refused' : 'no formula cell hit'}`)

fs.writeFileSync(path.join(outDir, 'expect.json'), JSON.stringify({
	source,
	target,
	sheet: sheetName,
	cells: [
		{ r: 3, c: 3, value: '魏成聪（面板改）', kind: 'text' },
		{ r: 4, c: 3, value: 123456.78, kind: 'number' },
		{ r: 4, c: 5, value: serial, kind: 'number' },
		{ r: 16, c: 1, value: '面板新增的一行说明 & <测试>', kind: 'text' },
	],
}, null, 1), 'utf8')

const failed = results.filter((entry) => !entry.ok)
console.log(`\n${results.length - failed.length}/${results.length} checks passed`)
console.log(`edited copy: ${target}`)
if (failed.length > 0) process.exitCode = 1
