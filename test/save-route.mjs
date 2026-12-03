/**
 * Integration test for the save route in lib/index.js.
 *
 * Drives the real handler with a fake DSH context (a `webServer.register`
 * collector), fake Node request streams and a fake response, against a copy of
 * a real workbook. No HTTP server and no DSH runtime are involved, but the
 * code path is the shipped one: route → validation → applyEdits → backup →
 * atomic write → next save's conflict token.
 *
 *   node test/save-route.mjs "<workbook.xlsm>" "<work-dir>"
 */
import fs from 'node:fs'
import path from 'node:path'
import crypto from 'node:crypto'
import { Readable } from 'node:stream'
import { apply } from '../lib/index.js'

const source = process.argv[2]
	?? 'F:/1 工作/2627财年/豪能股份/5、综合类/风险评估-成果包-豪能股份/E1006-JC-其他项目检查程序-2026-成都豪能.xlsm'
const workDir = process.argv[3] ?? path.join(import.meta.dirname, '_out')
fs.mkdirSync(workDir, { recursive: true })

const results = []
function check(name, ok, detail = '') {
	results.push({ name, ok })
	console.log(`${ok ? 'ok   ' : 'FAIL '} ${name}${detail === '' ? '' : ` — ${detail}`}`)
}

// ── fake DSH context: capture the three routes ───────────────────────────────
const routes = new Map()
const ctx = {
	effect(fn) { fn() },
	webServer: {
		register(options) {
			routes.set(options.path, options.handler)
			return () => routes.delete(options.path)
		},
	},
}
apply(ctx)
check('three routes registered', ['/preview-plus/alive', '/preview-plus/log', '/preview-plus/save'].every((route) => routes.has(route)),
	[...routes.keys()].join(' '))

async function call(route, method, body) {
	const handler = routes.get(route)
	const request = Readable.from(body === undefined ? [] : [Buffer.from(JSON.stringify(body), 'utf8')])
	request.method = method
	request.url = route
	const captured = { status: 0, headers: {}, text: '' }
	const response = {
		set statusCode(value) { captured.status = value },
		get statusCode() { return captured.status },
		setHeader(name, value) { captured.headers[name] = value },
		end(text) { captured.text = text ?? '' },
	}
	await handler(request, response)
	let parsed
	try {
		parsed = JSON.parse(captured.text)
	} catch {
		parsed = undefined
	}
	return { status: captured.status, body: parsed, text: captured.text }
}

const sha = (file) => crypto.createHash('sha256').update(fs.readFileSync(file)).digest('hex')
const sheet = 'FPYSTDLY-JC001'

// ── in-place save on a copy ─────────────────────────────────────────────────
const target = path.join(workDir, 'save-route-target.xlsm')
fs.copyFileSync(source, target)
const originalBytes = fs.readFileSync(target)
const originalHash = sha(target)

const editBody = {
	path: target,
	sha256: originalHash,
	mode: 'inplace',
	edits: [
		{ sheet, r: 3, c: 3, kind: 'text', value: '面板保存测试' },
		{ sheet, r: 4, c: 3, kind: 'number', value: '777.5' },
	],
}
const saved = await call('/preview-plus/save', 'POST', editBody)
check('in-place save returns 200', saved.status === 200 && saved.body?.ok === true, `${saved.status} ${saved.text.slice(0, 120)}`)
check('save reports the edited count', saved.body?.changed === 2, String(saved.body?.changed))
check('save wrote the file', sha(target) !== originalHash)
check('save left a timestamped backup', typeof saved.body?.backup === 'string' && fs.existsSync(saved.body.backup), String(saved.body?.backup))
check('backup still holds the original bytes', typeof saved.body?.backup === 'string' && sha(saved.body.backup) === originalHash)
check('save returns the new conflict token', saved.body?.sha256 === sha(target))

// The saved bytes must be a readable workbook; the client keeps that token, so
// a second edit against the same tab must succeed without a refresh.
const second = await call('/preview-plus/save', 'POST', {
	path: target,
	sha256: saved.body.sha256,
	mode: 'inplace',
	edits: [{ sheet, r: 3, c: 3, kind: 'text', value: '第二次保存' }],
})
check('second save with the returned token succeeds', second.status === 200 && second.body?.ok === true, `${second.status} ${second.text.slice(0, 120)}`)

// ── conflict: the file changed outside the preview ──────────────────────────
const conflict = await call('/preview-plus/save', 'POST', { ...editBody, sha256: originalHash })
check('stale token is refused', conflict.status === 409 && conflict.body?.ok === false, `${conflict.status}`)
check('conflict message names the cause', /改动|覆盖/.test(String(conflict.body?.message)), String(conflict.body?.message))

// ── copy mode leaves the original alone ─────────────────────────────────────
const beforeCopy = sha(target)
const copied = await call('/preview-plus/save', 'POST', {
	path: target,
	sha256: beforeCopy,
	mode: 'copy',
	edits: [{ sheet, r: 3, c: 3, kind: 'text', value: '另存测试' }],
})
check('copy mode returns 200', copied.status === 200 && copied.body?.ok === true, `${copied.status} ${copied.text.slice(0, 120)}`)
check('copy mode leaves the original untouched', sha(target) === beforeCopy)
check('copy mode writes a sibling file', typeof copied.body?.path === 'string' && copied.body.path !== target && fs.existsSync(copied.body.path), String(copied.body?.path))
check('copy mode makes no backup of the original', copied.body?.backup === undefined)

// ── rejections ──────────────────────────────────────────────────────────────
const missing = await call('/preview-plus/save', 'POST', { path: path.join(workDir, 'nope.xlsm'), edits: [{ sheet, r: 1, c: 0, kind: 'text', value: 'x' }] })
check('missing file is 404', missing.status === 404, String(missing.status))
const relative = await call('/preview-plus/save', 'POST', { path: 'not-absolute.xlsm', edits: [{ sheet, r: 1, c: 0, kind: 'text', value: 'x' }] })
check('relative path is refused', relative.status === 400 && /绝对路径/.test(String(relative.body?.message)), String(relative.body?.message))
const unsupported = await call('/preview-plus/save', 'POST', { path: path.join(workDir, 'x.docx'), edits: [{ sheet, r: 1, c: 0, kind: 'text', value: 'x' }] })
check('non-workbook suffix is refused', unsupported.status === 400 && /xlsm|xlsx/.test(String(unsupported.body?.message)), String(unsupported.body?.message))
const empty = await call('/preview-plus/save', 'POST', { path: target, sha256: sha(target), edits: [] })
check('empty edit list is refused', empty.status === 400, String(empty.status))
const wrongShape = await call('/preview-plus/save', 'POST', { path: target, sha256: sha(target), edits: [{ sheet, r: '3', c: 3, kind: 'text', value: 'x' }] })
check('malformed edit is refused', wrongShape.status === 400, String(wrongShape.status))
const method = await call('/preview-plus/save', 'GET', undefined)
check('GET on save is 405', method.status === 405, String(method.status))

const logs = routes.get('/preview-plus/log')
const logRead = await call('/preview-plus/log', 'GET', undefined)
check('save route logs its outcome', logRead.status === 200 && Array.isArray(logRead.body?.logs) && logRead.body.logs.some((entry) => entry.stage === 'save'),
	String(logRead.body?.logs?.length))
void logs

const failed = results.filter((entry) => !entry.ok)
console.log(`\n${results.length - failed.length}/${results.length} checks passed`)
if (failed.length > 0) process.exitCode = 1
