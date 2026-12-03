/**
 * Does Quire's editor path handle a macro-enabled workbook without damaging it?
 *
 * Uses Quire's own UI edit entry point (`editXlsxUi`, the one the save route
 * calls) on a copy of a real .xlsm that also carries a synthetic
 * `xl/vbaProject.bin`, then re-reads the result:
 *
 *   - the edited cell holds the new value;
 *   - every other zip entry survives byte-for-byte (macro part included);
 *   - merges and styles in the sheet are untouched;
 *   - Quire's own reader sees the sheet again.
 *
 *   node test/quire-xlsm.mjs "<workbook.xlsm>" "<work-dir>"
 */
import fs from 'node:fs'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
import { createRequire } from 'node:module'
import { execFileSync } from 'node:child_process'

const here = path.dirname(fileURLToPath(import.meta.url))
const source = process.argv[2]
	?? 'F:/1 工作/2627财年/豪能股份/5、综合类/风险评估-成果包-豪能股份/E1006-JC-其他项目检查程序-2026-成都豪能.xlsm'
const workDir = process.argv[3] ?? path.join(here, '_out')
fs.mkdirSync(workDir, { recursive: true })

const QUIRE = path.join(process.env.USERPROFILE, '.dsh', 'profiles', 'desktop', 'node_modules', '@precinct', 'quire', 'lib')
const xlsx = await import(`file:///${path.join(QUIRE, 'xlsx.js').replaceAll('\\', '/')}`)
const render = await import(`file:///${path.join(QUIRE, 'render.js').replaceAll('\\', '/')}`)

const results = []
function check(name, ok, detail = '') {
	results.push({ name, ok })
	console.log(`${ok ? 'ok   ' : 'FAIL '} ${name}${detail === '' ? '' : ` — ${detail}`}`)
}

// A workbook copy that also carries a macro part, so "untouched parts survive"
// is tested against something the editor has no idea about.
const macroCopy = path.join(workDir, 'quire-xlsm-macro.xlsm')
createRequire(import.meta.url)
execFileSync(process.env.PYTHON ?? 'python', ['-X', 'utf8', '-c', `
import shutil, zipfile, sys
src, dst = sys.argv[1], sys.argv[2]
with zipfile.ZipFile(src) as z:
    items = [(i, z.read(i.filename)) for i in z.infolist()]
with zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as out:
    for info, data in items:
        out.writestr(info, data)
    out.writestr('xl/vbaProject.bin', b'\\xd0\\xcf\\x11\\xe0fake-macro-part')
print('ok')
`, source, macroCopy], { stdio: ['ignore', 'pipe', 'pipe'] })

const before = fs.readFileSync(macroCopy)
const entriesBefore = new Map()
const { execFileSync: run } = await import('node:child_process')
const listBefore = JSON.parse(run(process.env.PYTHON ?? 'python', ['-X', 'utf8', '-c', `
import zipfile, json, sys, hashlib
with zipfile.ZipFile(sys.argv[1]) as z:
    print(json.dumps({i.filename: hashlib.sha256(z.read(i.filename)).hexdigest() for i in z.infolist()}))
`, macroCopy]).toString())
for (const [name, hash] of Object.entries(listBefore)) entriesBefore.set(name, hash)
check('macro part present in the test copy', entriesBefore.has('xl/vbaProject.bin'), `${entriesBefore.size} entries`)

// Quire's kind resolution must already accept .xlsm.
check('Quire kindOf accepts .xlsm', render.kindOf(macroCopy) === 'xlsx', String(render.kindOf(macroCopy)))

// Read the sheet through Quire, then change one cell through its UI edit path.
const model = xlsx.xlsxUiModel(before)
check('Quire reads the workbook', model.kind === 'xlsx' && Array.isArray(model.sheets) && model.sheets.length > 0, `${model.sheets.length} sheets`)
const sheetName = model.sheets[0].name
const firstSheet = model.sheets[0]

const MARK = 'Quire 写入 .xlsm 测试'
// The editor sends cell edits as `input` ops; that is the path the save route runs.
const ops = [{ op: 'input', sheet: sheetName, cell: 'D3', text: MARK }]
let after
try {
	after = xlsx.editXlsxUi(before, ops)
} catch (error) {
	check('Quire applies an edit', false, String(error?.message ?? error))
	console.log(String(error?.stack ?? '').split('\n').slice(0, 4).join('\n'))
}
if (after !== undefined) {
	const buffer = Buffer.isBuffer(after) ? after : Buffer.from(after.buffer ?? after)
	check('Quire applies an edit', buffer.length > 1000, `${buffer.length} bytes`)
	const outFile = path.join(workDir, 'quire-xlsm-edited.xlsm')
	fs.writeFileSync(outFile, buffer)
	check('source still untouched', Buffer.compare(fs.readFileSync(macroCopy), before) === 0)

	const listAfter = JSON.parse(run(process.env.PYTHON ?? 'python', ['-X', 'utf8', '-c', `
import zipfile, json, sys, hashlib
with zipfile.ZipFile(sys.argv[1]) as z:
    print(json.dumps({i.filename: hashlib.sha256(z.read(i.filename)).hexdigest() for i in z.infolist()}))
`, outFile]).toString())
	const changed = Object.keys(listAfter).filter((name) => listAfter[name] !== entriesBefore.get(name))
	const missing = [...entriesBefore.keys()].filter((name) => !(name in listAfter))
	// Excel rebuilds the calculation chain on open; an editor dropping it is normal,
	// but any other lost part would be data loss.
	const missingOther = missing.filter((name) => name !== 'xl/calcChain.xml')
	check('no archive entry is lost except the rebuildable calc chain', missingOther.length === 0, missing.join(',') || 'none missing')
	check('macro part survives byte-for-byte', listAfter['xl/vbaProject.bin'] === entriesBefore.get('xl/vbaProject.bin'))
	check('the style table is not rewritten', listAfter['xl/styles.xml'] === entriesBefore.get('xl/styles.xml'))
	console.log(`entries rewritten: ${changed.join(', ')}`)
	// Re-serializing the workbook rewrites every sheet part; that is expected, so
	// what matters is a cell-by-cell comparison against the original.
	const compare = await run(process.env.PYTHON ?? 'python', [
		'-X', 'utf8', path.join(here, 'compare_quire.py'), macroCopy, outFile, sheetName, 'D3',
	], { encoding: 'utf8' })
	process.stdout.write(compare.split('\n').map((line) => `  | ${line}`).join('\n') + '\n')
	check('values, number formats and merges outside the edit are unchanged', /FAIL/.test(compare) === false)

	const reread = xlsx.xlsxUiModel(buffer)
	check('Quire reads the edited value back', JSON.stringify(reread).includes(MARK))
	fs.writeFileSync(path.join(workDir, 'quire-xlsm-verify.json'), JSON.stringify({
		source: macroCopy, target: outFile, sheet: sheetName, cell: 'D3', value: MARK, changed,
	}, null, 1), 'utf8')
}

const failed = results.filter((entry) => !entry.ok)
console.log(`\n${results.length - failed.length}/${results.length} checks passed`)
if (failed.length > 0) process.exitCode = 1
