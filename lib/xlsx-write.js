/**
 * Host-side workbook writer for dsh-preview-plus.
 *
 * Saves edited cell values back into an OOXML package (.xlsx/.xlsm/.xltx/.xltm).
 * The rules that keep a client workpaper intact:
 *
 *   - only the worksheet parts that actually changed are rewritten; every other
 *     zip entry is copied with its original compressed bytes, so macros, styles,
 *     drawings, merges, print settings and embedded objects keep their exact
 *     bits;
 *   - a cell keeps its `s` style index, so number formats and fonts survive; the
 *     old `<f>` formula is never silently replaced — a formula cell refuses the
 *     edit;
 *   - `<calcPr fullCalcOnLoad="1">` is set, so Excel recalculates on open instead
 *     of showing stale cached results;
 *   - strings are written inline (`t="inlineStr"`), leaving the shared-string
 *     table alone.
 *
 * Everything here is pure Node (no filesystem, no DSH services): the caller
 * reads the bytes, hashes them, writes the result, and keeps the backup.
 */
import { deflateRawSync, inflateRawSync } from 'node:zlib'

const SIG_LOCAL = 0x04034b50
const SIG_CENTRAL = 0x02014b50
const SIG_EOCD = 0x06054b50
const SIG_ZIP64_EOCD = 0x06064b50
const SIG_ZIP64_LOCATOR = 0x07064b50

const u16 = (bytes, at) => bytes[at] | (bytes[at + 1] << 8)
const u32 = (bytes, at) => ((bytes[at] | (bytes[at + 1] << 8) | (bytes[at + 2] << 16) | (bytes[at + 3] << 24)) >>> 0)

const CRC_TABLE = (() => {
	const table = new Int32Array(256)
	for (let index = 0; index < 256; index++) {
		let value = index
		for (let bit = 0; bit < 8; bit++) value = value & 1 ? 0xedb88320 ^ (value >>> 1) : value >>> 1
		table[index] = value
	}
	return table
})()

function crc32(bytes) {
	let crc = -1
	for (let index = 0; index < bytes.length; index++) crc = CRC_TABLE[(crc ^ bytes[index]) & 0xff] ^ (crc >>> 8)
	return (crc ^ -1) >>> 0
}

/** Read the archive's central directory without decompressing anything. */
export function readArchive(buffer) {
	let eocd = -1
	for (let at = buffer.length - 22; at >= Math.max(0, buffer.length - 22 - 0xffff); at--) {
		if (u32(buffer, at) === SIG_EOCD) {
			eocd = at
			break
		}
	}
	if (eocd < 0) throw new Error('不是 zip 包（找不到中央目录）')
	// Zip64 archives name their real directory elsewhere; refuse rather than corrupt.
	for (let at = eocd; at >= Math.max(0, eocd - 64); at--) {
		if (u32(buffer, at) === SIG_ZIP64_LOCATOR) throw new Error('zip64 包暂不支持写回')
	}
	const total = u16(buffer, eocd + 10)
	let at = u32(buffer, eocd + 16)
	const entries = []
	for (let index = 0; index < total; index++) {
		if (u32(buffer, at) !== SIG_CENTRAL) break
		const flags = u16(buffer, at + 8)
		const method = u16(buffer, at + 10)
		const time = u16(buffer, at + 12)
		const date = u16(buffer, at + 14)
		const crc = u32(buffer, at + 16)
		const compSize = u32(buffer, at + 20)
		const size = u32(buffer, at + 24)
		const nameLen = u16(buffer, at + 28)
		const extraLen = u16(buffer, at + 30)
		const commentLen = u16(buffer, at + 32)
		const internalAttr = u16(buffer, at + 36)
		const externalAttr = u32(buffer, at + 38)
		const localAt = u32(buffer, at + 42)
		const name = buffer.subarray(at + 46, at + 46 + nameLen).toString('utf8')
		if (compSize === 0xffffffff || size === 0xffffffff || localAt === 0xffffffff) throw new Error('zip64 包暂不支持写回')
		entries.push({ name, flags, method, time, date, crc, compSize, size, internalAttr, externalAttr, localAt })
		at += 46 + nameLen + extraLen + commentLen
	}
	for (const entry of entries) {
		const at2 = entry.localAt
		if (u32(buffer, at2) !== SIG_LOCAL) throw new Error(`zip 项 ${entry.name} 的本地头损坏`)
		entry.dataAt = at2 + 30 + u16(buffer, at2 + 26) + u16(buffer, at2 + 28)
		entry.raw = buffer.subarray(entry.dataAt, entry.dataAt + entry.compSize)
	}
	return entries
}

/** Uncompressed bytes of one entry. */
export function readEntry(entry) {
	if (entry.method === 0) return Buffer.from(entry.raw)
	if (entry.method === 8) return inflateRawSync(entry.raw)
	throw new Error(`${entry.name} 使用了不支持的压缩方式 ${entry.method}`)
}

/** Text of one entry, or undefined when absent. */
export function readText(entries, name) {
	const entry = entries.find((candidate) => candidate.name === name)
	return entry === undefined ? undefined : readEntry(entry).toString('utf8')
}

/**
 * Rebuild the archive, replacing only the entries whose uncompressed text
 * changed and copying every other entry's compressed bytes verbatim.
 * @param entries directory from {@link readArchive}.
 * @param replacements map of entry name to new uncompressed Buffer.
 * @returns a complete zip Buffer.
 */
export function rebuildArchive(entries, replacements) {
	const locals = []
	const centrals = []
	let offset = 0
	for (const entry of entries) {
		const replacement = replacements.get(entry.name)
		const data = replacement === undefined ? entry.raw : deflateRawSync(replacement, { level: 6 })
		const method = replacement === undefined ? entry.method : 8
		const size = replacement === undefined ? entry.size : replacement.length
		const crc = replacement === undefined ? entry.crc : crc32(replacement)
		const nameBytes = Buffer.from(entry.name, 'utf8')
		const local = Buffer.alloc(30 + nameBytes.length)
		local.writeUInt32LE(SIG_LOCAL, 0)
		local.writeUInt16LE(20, 4)
		local.writeUInt16LE(entry.flags, 6)
		local.writeUInt16LE(method, 8)
		local.writeUInt16LE(entry.time, 10)
		local.writeUInt16LE(entry.date, 12)
		local.writeUInt32LE(crc, 14)
		local.writeUInt32LE(data.length, 18)
		local.writeUInt32LE(size, 22)
		local.writeUInt16LE(nameBytes.length, 26)
		local.writeUInt16LE(0, 28)
		nameBytes.copy(local, 30)
		locals.push(local, data)
		centrals.push({
			nameBytes, flags: entry.flags, method, time: entry.time, date: entry.date,
			crc, compSize: data.length, size, internalAttr: entry.internalAttr,
			externalAttr: entry.externalAttr, localAt: offset,
		})
		offset += local.length + data.length
	}
	const centralParts = []
	let centralSize = 0
	for (const central of centrals) {
		const header = Buffer.alloc(46 + central.nameBytes.length)
		header.writeUInt32LE(SIG_CENTRAL, 0)
		header.writeUInt16LE(20, 4)
		header.writeUInt16LE(20, 6)
		header.writeUInt16LE(central.flags, 8)
		header.writeUInt16LE(central.method, 10)
		header.writeUInt16LE(central.time, 12)
		header.writeUInt16LE(central.date, 14)
		header.writeUInt32LE(central.crc, 16)
		header.writeUInt32LE(central.compSize, 20)
		header.writeUInt32LE(central.size, 24)
		header.writeUInt16LE(central.nameBytes.length, 28)
		header.writeUInt16LE(0, 30)
		header.writeUInt16LE(0, 32)
		header.writeUInt16LE(0, 34)
		header.writeUInt16LE(central.internalAttr, 36)
		header.writeUInt32LE(central.externalAttr, 38)
		header.writeUInt32LE(central.localAt, 42)
		central.nameBytes.copy(header, 46)
		centralParts.push(header)
		centralSize += header.length
	}
	const eocd = Buffer.alloc(22)
	eocd.writeUInt32LE(SIG_EOCD, 0)
	eocd.writeUInt16LE(centrals.length, 8)
	eocd.writeUInt16LE(centrals.length, 10)
	eocd.writeUInt32LE(centralSize, 12)
	eocd.writeUInt32LE(offset, 16)
	return Buffer.concat([...locals, ...centralParts, eocd])
}

// ── xml helpers ──────────────────────────────────────────────────────────────
const escapeXml = (text) => text
	.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;')
	.replaceAll('"', '&quot;').replaceAll("'", '&apos;')

const unescapeXml = (text) => text.replace(/&(#x?[0-9a-fA-F]+|lt|gt|amp|quot|apos);/g, (match, group) => {
	if (group === 'lt') return '<'
	if (group === 'gt') return '>'
	if (group === 'amp') return '&'
	if (group === 'quot') return '"'
	if (group === 'apos') return "'"
	const code = group[0] === '#' ? (group[1] === 'x' || group[1] === 'X' ? parseInt(group.slice(2), 16) : parseInt(group.slice(1), 10)) : NaN
	return Number.isFinite(code) ? String.fromCodePoint(code) : match
})

function parseAttrs(text) {
	const out = Object.create(null)
	const re = /([A-Za-z_][\w.:-]*)\s*=\s*"([^"]*)"/g
	let match
	while ((match = re.exec(text)) !== null) out[match[1]] = unescapeXml(match[2])
	return out
}

/** Spreadsheet column label for a zero-based index. */
export function columnLabel(index) {
	let left = index + 1
	let out = ''
	while (left > 0) {
		const rem = (left - 1) % 26
		out = String.fromCharCode(65 + rem) + out
		left = Math.floor((left - 1) / 26)
	}
	return out
}

/** Serial day number of an ISO date (1900 date system), or undefined. */
export function serialOfDate(iso) {
	const match = /^(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{2}):(\d{2})(?::(\d{2}))?)?$/.exec(iso)
	if (match === null) return undefined
	const [, year, month, day, hour, minute, second] = match
	const stamp = Date.UTC(Number(year), Number(month) - 1, Number(day), Number(hour ?? 0), Number(minute ?? 0), Number(second ?? 0))
	const serial = stamp / 86400000 + 25569
	return Number.isFinite(serial) ? Math.round(serial * 86400) / 86400 : undefined
}

/**
 * Set one cell's value inside a worksheet XML string.
 * @param xml worksheet part text.
 * @param r one-based row number.
 * @param c zero-based column index.
 * @param value display text already converted to what the cell should store.
 * @param kind 'number' stores `<v>`, anything else stores an inline string.
 * @returns the patched XML text.
 */
export function setCellValue(xml, r, c, kind, value) {
	const reference = `${columnLabel(c)}${r}`
	const rows = []
	const rowRe = /<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g
	let match
	let sheetData = /<sheetData\b[^>]*>([\s\S]*?)<\/sheetData>/.exec(xml)
	let emptySheetData = false
	if (sheetData === null) {
		const selfClosed = /<sheetData\s*\/>/.exec(xml)
		if (selfClosed === null) throw new Error('工作表里没有 sheetData 节')
		sheetData = { 0: selfClosed[0], 1: '', index: selfClosed.index }
		emptySheetData = true
	}

	while ((match = rowRe.exec(sheetData[1])) !== null) {
		const attrsText = match[1]
		const attrs = parseAttrs(attrsText)
		const number = Number(attrs.r)
		const inner = match[2] ?? ''
		const cells = []
		const cellRe = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g
		let cellMatch
		while ((cellMatch = cellRe.exec(inner)) !== null) {
			const cellAttrs = parseAttrs(cellMatch[1])
			const letters = /^([A-Z]+)/.exec(cellAttrs.r ?? '')
			cells.push({
				column: letters === null ? -1 : [...letters[1]].reduce((total, letter) => total * 26 + letter.charCodeAt(0) - 64, 0) - 1,
				style: cellAttrs.s,
				formula: /<f\b[^>]*\/>|<f\b[^>]*>[\s\S]*?<\/f>/.test(cellMatch[2] ?? ''),
				raw: cellMatch[0],
			})
		}
		rows.push({ number: Number.isFinite(number) ? number : rows.length + 1, attrsText, raw: match[0], cells, touched: false })
	}

	const render = (target) => {
		const sorted = [...target.cells].sort((left, right) => left.column - right.column).map((cell) => cell.raw).join('')
		return target.attrsText === undefined ? `<row r="${target.number}">${sorted}</row>` : `<row${target.attrsText}>${sorted}</row>`
	}
	const buildCell = (style) => `<c r="${reference}"${style === undefined ? '' : ` s="${style}"`}${kind === 'number' ? '' : ' t="inlineStr"'}>`
		+ (kind === 'number' ? `<v>${escapeXml(value)}</v>` : `<is><t xml:space="preserve">${escapeXml(value)}</t></is>`)
		+ '</c>'

	const target = rows.find((row) => row.number === r)
	if (target !== undefined) {
		const existing = target.cells.find((cell) => cell.column === c)
		if (existing !== undefined && existing.formula) throw new Error(`${reference} 含公式，不能在这里改`)
		if (existing === undefined) target.cells.push({ column: c, raw: buildCell(undefined) })
		else existing.raw = buildCell(existing.style)
		target.touched = true
	} else {
		rows.push({ number: r, cells: [{ column: c, raw: buildCell(undefined) }], touched: true })
	}

	rows.sort((left, right) => left.number - right.number)
	const rebuilt = rows.map((row) => (row.touched ? render(row) : row.raw)).join('')
	const patched = xml.slice(0, sheetData.index) + `<sheetData>${rebuilt}</sheetData>`
		+ xml.slice(sheetData.index + sheetData[0].length)
	// A stale `<dimension>` makes Excel open with a wider selection; drop it.
	return patched.replace(/<dimension\b[^>]*\/>/g, '')
}

/** Map a worksheet name to its part name. */
export function sheetParts(workbookXml, relsXml) {
	const rels = new Map()
	const relRe = /<Relationship\b([^>]*?)\/?>/g
	let match
	while ((match = relRe.exec(relsXml ?? '')) !== null) {
		const attrs = parseAttrs(match[1])
		if (attrs.Id !== undefined && attrs.Target !== undefined) rels.set(attrs.Id, attrs.Target)
	}
	const parts = new Map()
	const sheetRe = /<sheet\b([^>]*?)\/?>/g
	while ((match = sheetRe.exec(workbookXml ?? '')) !== null) {
		const attrs = parseAttrs(match[1])
		if (attrs.name === undefined) continue
		const target = rels.get(attrs['r:id'] ?? attrs.id)
		if (target === undefined) continue
		parts.set(attrs.name, target.startsWith('/') ? target.slice(1) : `xl/${target}`.replace(/\/\.\//g, '/'))
	}
	return parts
}

/** Ask Excel to recalculate on open so edited values do not leave stale totals. */
export function markForRecalculation(workbookXml) {
	if (/<calcPr\b/.test(workbookXml)) {
		return workbookXml.replace(/<calcPr\b([^>]*?)\/?>/, (tag, attrs) => {
			const cleaned = attrs.replace(/\s*fullCalcOnLoad="[^"]*"/g, '')
			return `<calcPr${cleaned} fullCalcOnLoad="1"/>`
		})
	}
	return workbookXml.replace(/<\/workbook>/, '<calcPr fullCalcOnLoad="1"/></workbook>')
}

/**
 * Apply cell edits to a workbook's bytes.
 * @param buffer original package bytes.
 * @param edits `{ sheet, r, c, kind, value }` entries; `r` one-based, `c` zero-based.
 * @returns `{ buffer, changed }` with the rebuilt package.
 */
export function applyEdits(buffer, edits) {
	if (edits.length === 0) throw new Error('没有要保存的修改')
	const entries = readArchive(buffer)
	const workbookXml = readText(entries, 'xl/workbook.xml')
	if (workbookXml === undefined) throw new Error('包里没有 xl/workbook.xml')
	const parts = sheetParts(workbookXml, readText(entries, 'xl/_rels/workbook.xml.rels'))
	const replacements = new Map()
	const byPart = new Map()
	for (const edit of edits) {
		const part = parts.get(edit.sheet)
		if (part === undefined) throw new Error(`找不到工作表「${edit.sheet}」`)
		const list = byPart.get(part) ?? []
		list.push(edit)
		byPart.set(part, list)
	}
	for (const [part, list] of byPart) {
		const original = readText(entries, part)
		if (original === undefined) throw new Error(`找不到工作表部件 ${part}`)
		let xml = original
		for (const edit of list) xml = setCellValue(xml, edit.r, edit.c, edit.kind, edit.value)
		replacements.set(part, Buffer.from(xml, 'utf8'))
	}
	replacements.set('xl/workbook.xml', Buffer.from(markForRecalculation(workbookXml), 'utf8'))
	return { buffer: rebuildArchive(entries, replacements), changed: edits.length }
}
