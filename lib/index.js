/**
 * Host half of dsh-preview-plus.
 *
 * The previews themselves are browser-side: they register renderers into the
 * document-preview registry that `@deepseek-ai/dsh-client-ui-sidebar-documentpreview`
 * provides. This half owns two things the browser cannot do alone:
 *
 *   - diagnostic routes, so the browser half's state can be checked without
 *     opening DevTools (the Desktop web surface refuses bare URLs):
 *       POST /preview-plus/alive   — client half mounted
 *       GET  /preview-plus/alive   — { alive, lastPing, pingCount }
 *       POST /preview-plus/log     — client half reports one stage
 *       GET  /preview-plus/log     — { logs }
 *   - `POST /preview-plus/save`: write edited cell values back into an OOXML
 *     workbook, with a timestamped backup, an unchanged-bytes check and a hard
 *     refusal when the file has been touched elsewhere.
 */
import fs from 'node:fs/promises'
import { createHash } from 'node:crypto'
import { basename, dirname, extname, isAbsolute, join } from 'node:path'
import { applyEdits } from './xlsx-write.js'

export const inject = ['webServer']

const WRITABLE = new Set(['.xlsm', '.xlsx', '.xltx', '.xltm'])
const MAX_BYTES = 80 * 1024 * 1024

let lastPing = 0
let pingCount = 0
const logs = []

function readJson(req) {
	return new Promise((resolve) => {
		const chunks = []
		req.on('data', (chunk) => chunks.push(chunk))
		req.on('end', () => {
			try {
				resolve(JSON.parse(Buffer.concat(chunks).toString('utf8') || '{}'))
			} catch {
				resolve({})
			}
		})
	})
}

function json(res, status, body) {
	res.statusCode = status
	res.setHeader('content-type', 'application/json')
	res.end(JSON.stringify(body))
}

const sha256 = (bytes) => createHash('sha256').update(bytes).digest('hex')

function stamp() {
	const now = new Date()
	const pad = (value) => String(value).padStart(2, '0')
	return `${now.getFullYear()}${pad(now.getMonth() + 1)}${pad(now.getDate())}-${pad(now.getHours())}${pad(now.getMinutes())}${pad(now.getSeconds())}`
}

/** Whether a path may be written by the save route. */
function writablePath(target) {
	if (typeof target !== 'string' || target === '') return '缺少文件路径'
	if (!isAbsolute(target)) return '只能保存绝对路径的文件'
	if (!WRITABLE.has(extname(target).toLowerCase())) return '只支持写回 xlsm / xlsx / xltx / xltm'
	return undefined
}

/** Validate and apply one save request; returns a response body and status. */
async function save(body) {
	const target = body?.path
	const problem = writablePath(target)
	if (problem !== undefined) return { status: 400, body: { ok: false, message: problem } }
	const edits = Array.isArray(body.edits) ? body.edits : []
	if (edits.length === 0) return { status: 400, body: { ok: false, message: '没有要保存的修改' } }
	for (const edit of edits) {
		if (typeof edit?.sheet !== 'string' || !Number.isInteger(edit.r) || !Number.isInteger(edit.c)
			|| typeof edit.value !== 'string' || !['number', 'text'].includes(edit.kind)) {
			return { status: 400, body: { ok: false, message: '修改项格式不正确' } }
		}
	}

	let stat
	try {
		stat = await fs.stat(target)
	} catch {
		return { status: 404, body: { ok: false, message: '找不到文件，可能已被移动或删除' } }
	}
	if (!stat.isFile()) return { status: 400, body: { ok: false, message: '该路径不是普通文件' } }
	if (stat.size > MAX_BYTES) return { status: 400, body: { ok: false, message: '文件超过 80MB，暂不支持写回' } }

	const current = await fs.readFile(target)
	if (typeof body.sha256 === 'string' && body.sha256 !== '' && sha256(current) !== body.sha256) {
		return { status: 409, body: { ok: false, message: '文件已被其他程序改动（或用 Excel 存过），刷新预览后再改，避免互相覆盖' } }
	}

	const directory = dirname(target)
	const extension = extname(target)
	const stem = basename(target, extension)
	const copy = body.mode === 'copy'
	const destination = copy ? join(directory, `${stem}-修订-${stamp()}${extension}`) : target

	let patched
	try {
		patched = applyEdits(current, edits)
	} catch (error) {
		return { status: 422, body: { ok: false, message: String(error?.message ?? error) } }
	}

	let backup
	try {
		if (!copy) {
			backup = join(directory, `${stem}.bak-${stamp()}${extension}`)
			await fs.copyFile(target, backup)
		}
		const temporary = join(directory, `.${basename(destination)}.dsh-preview-plus.tmp`)
		await fs.writeFile(temporary, patched.buffer)
		await fs.rename(temporary, destination)
	} catch (error) {
		const code = String(error?.code ?? '')
		const message = code === 'EPERM' || code === 'EBUSY' || code === 'EACCES'
			? '文件正被 Excel / WPS 等程序占用，关掉后重试（或改用另存副本）'
			: `写入失败：${error?.message ?? error}`
		return { status: 409, body: { ok: false, message, backup } }
	}
	return {
		status: 200,
		body: {
			ok: true,
			mode: copy ? 'copy' : 'inplace',
			path: destination,
			backup,
			changed: patched.changed,
			sha256: sha256(patched.buffer),
		},
	}
}

export function apply(ctx) {
	ctx.effect(
		() =>
			ctx.webServer.register({
				kind: 'exact',
				path: '/preview-plus/alive',
				handler: (req, res) => {
					if (req.method === 'POST') {
						lastPing = Date.now()
						pingCount += 1
						json(res, 200, { ok: true })
						return
					}
					if (req.method !== 'GET') {
						json(res, 405, { ok: false, message: 'method not allowed' })
						return
					}
					json(res, 200, { alive: lastPing !== 0, lastPing, pingCount })
				},
			}),
		'preview-plus: alive route',
	)

	ctx.effect(
		() =>
			ctx.webServer.register({
				kind: 'exact',
				path: '/preview-plus/log',
				handler: async (req, res) => {
					if (req.method === 'POST') {
						const body = await readJson(req)
						logs.push({ t: Date.now(), ...body })
						if (logs.length > 80) logs.shift()
						json(res, 200, { ok: true })
						return
					}
					if (req.method !== 'GET') {
						json(res, 405, { ok: false, message: 'method not allowed' })
						return
					}
					json(res, 200, { logs })
				},
			}),
		'preview-plus: log route',
	)

	ctx.effect(
		() =>
			ctx.webServer.register({
				kind: 'exact',
				path: '/preview-plus/save',
				handler: async (req, res) => {
					if (req.method !== 'POST') {
						json(res, 405, { ok: false, message: 'method not allowed' })
						return
					}
					let body
					try {
						body = await readJson(req)
					} catch {
						body = {}
					}
					let result
					try {
						result = await save(body)
					} catch (error) {
						result = { status: 500, body: { ok: false, message: String(error?.message ?? error) } }
					}
					logs.push({ t: Date.now(), stage: 'save', mode: body?.mode, changed: result.body.changed, status: result.status, path: result.body.path })
					if (logs.length > 80) logs.shift()
					json(res, result.status, result.body)
				},
			}),
		'preview-plus: save route',
	)
}

