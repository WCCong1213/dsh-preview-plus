/**
 * Browser half of dsh-preview-plus.
 *
 * The built-in document preview (ui-sidebar-documentpreview) registers a fixed
 * suffix list per renderer and keeps a list of "known binary, no renderer"
 * suffixes that show the unsupported empty state. Macro-enabled Office files
 * are the visible gap: an .xlsm workbook is byte-for-byte the same OOXML
 * package as .xlsx (plus vbaProject.bin), yet neither the spreadsheet renderer
 * (xlsx/xls/csv/tsv) nor the Office renderer (doc/docx/ppt/pptx) declares it, so
 * the panel dead-ends on 「该格式文件暂时无法预览」.
 *
 * This plugin registers extra renderers into the same public registry
 * (`ctx.documentPreviews`) and the keyed body slot
 * (`sidebar.right.tab.document`), which is how the built-in renderers do it:
 *
 *   - spreadsheets  .xlsm .xltx .xltm   parsed here (zip + sheet XML → grid)
 *   - media         video/audio suffixes played from a Blob URL
 *   - archive       .zip entries listed
 *   - binary card   remaining known binary suffixes: size, sniffed kind, head
 *
 * Everything below the CORE markers is dependency-free and works in Node as
 * well, so test/ooxml.mjs can run the parser against a real workbook.
 */
window.__ModuleLoader__.load({
	id: 'dsh-preview-plus',
	factory(require) {
		const React = require('react');
		const h = React.createElement;
		const VERSION = '0.4.0';
		const NS = 'previewPlus';
		const ID_SPREADSHEET = 'dsh-preview-plus/spreadsheet';
		const ID_MEDIA = 'dsh-preview-plus/media';
		const ID_ARCHIVE = 'dsh-preview-plus/archive';
		const ID_BINARY = 'dsh-preview-plus/binary';

		// #region CORE-BEGIN
		// ── zip ──────────────────────────────────────────────────────────────────
		const SIG_EOCD = 0x06054b50;
		const SIG_CENTRAL = 0x02014b50;
		const SIG_LOCAL = 0x04034b50;

		/** 16-bit little-endian read. */
		function u16(view, at) {
			return view[at] | (view[at + 1] << 8);
		}

		/** 32-bit little-endian read. */
		function u32(view, at) {
			return ((view[at] | (view[at + 1] << 8) | (view[at + 2] << 16) | (view[at + 3] << 24)) >>> 0);
		}

		function decodeUtf8(bytes) {
			return new TextDecoder('utf-8').decode(bytes);
		}

		/** Locate the end-of-central-directory record, scanning past an optional comment. */
		function findEocd(bytes) {
			const floor = Math.max(0, bytes.length - 22 - 0xffff);
			for (let at = bytes.length - 22; at >= floor; at--) {
				if (u32(bytes, at) === SIG_EOCD) return at;
			}
			return -1;
		}

		/** Inflate one raw-deflate payload with the platform's own decompressor. */
		async function inflateRaw(bytes) {
			if (typeof DecompressionStream !== 'function') throw new Error('deflate-raw is unavailable');
			const stream = new Blob([bytes]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
			return new Uint8Array(await new Response(stream).arrayBuffer());
		}

		/**
		 * Read an archive's central directory and expose entry reads.
		 * @param bytes complete archive bytes.
		 * @returns names, entries, and lazy readers.
		 */
		async function openZip(bytes) {
			const eocd = findEocd(bytes);
			if (eocd < 0) throw new Error('not a zip archive');
			const total = u16(bytes, eocd + 10);
			let at = u32(bytes, eocd + 16);
			const index = new Map();
			for (let n = 0; n < total; n++) {
				if (u32(bytes, at) !== SIG_CENTRAL) break;
				const method = u16(bytes, at + 10);
				const compSize = u32(bytes, at + 20);
				const size = u32(bytes, at + 24);
				const nameLen = u16(bytes, at + 28);
				const extraLen = u16(bytes, at + 30);
				const commentLen = u16(bytes, at + 32);
				const localAt = u32(bytes, at + 42);
				const name = decodeUtf8(bytes.subarray(at + 46, at + 46 + nameLen));
				index.set(name, {
					name, method, compSize, size, localAt,
					zip64: compSize === 0xffffffff || size === 0xffffffff || localAt === 0xffffffff,
				});
				at += 46 + nameLen + extraLen + commentLen;
			}
			const api = {
				names: [...index.keys()],
				entries: [...index.values()],
				has: (name) => index.has(name),
				async read(name) {
					const entry = index.get(name);
					if (entry === undefined) return undefined;
					if (entry.zip64) throw new Error('zip64 is unsupported');
					const at2 = entry.localAt;
					if (u32(bytes, at2) !== SIG_LOCAL) throw new Error('bad local header');
					const start = at2 + 30 + u16(bytes, at2 + 26) + u16(bytes, at2 + 28);
					const raw = bytes.subarray(start, start + entry.compSize);
					if (entry.method === 0) return raw;
					if (entry.method === 8) return await inflateRaw(raw);
					throw new Error('unsupported compression method ' + entry.method);
				},
				async text(name) {
					const data = await api.read(name);
					return data === undefined ? undefined : decodeUtf8(data);
				},
			};
			return api;
		}

		// ── xml ──────────────────────────────────────────────────────────────────
		function unescapeXml(text) {
			if (text.indexOf('&') < 0) return text;
			return text.replace(/&(#x?[0-9a-fA-F]+|lt|gt|amp|quot|apos);/g, (match, group) => {
				if (group === 'lt') return '<';
				if (group === 'gt') return '>';
				if (group === 'amp') return '&';
				if (group === 'quot') return '"';
				if (group === 'apos') return "'";
				const code = group[0] === '#'
					? (group[1] === 'x' || group[1] === 'X' ? parseInt(group.slice(2), 16) : parseInt(group.slice(1), 10))
					: NaN;
				return Number.isFinite(code) && code >= 0 && code <= 0x10ffff ? String.fromCodePoint(code) : match;
			});
		}

		function parseAttrs(text) {
			const out = Object.create(null);
			const re = /([A-Za-z_][\w.:-]*)\s*=\s*"([^"]*)"/g;
			let match;
			while ((match = re.exec(text)) !== null) out[match[1]] = unescapeXml(match[2]);
			return out;
		}

		/** Concatenate every <t> run, dropping phonetic runs Excel adds for CJK. */
		function plainTextOf(xml) {
			const cleaned = xml.replace(/<rPh\b[\s\S]*?<\/rPh>/g, '');
			let out = '';
			const re = /<t\b[^>]*>([\s\S]*?)<\/t>/g;
			let match;
			while ((match = re.exec(cleaned)) !== null) out += unescapeXml(match[1]);
			return out.replace(/\r\n?/g, '\n');
		}

		function vTag(inner) {
			const match = /<v\b[^>]*>([\s\S]*?)<\/v>/.exec(inner);
			return match === null ? undefined : unescapeXml(match[1]);
		}

		function inlineText(inner) {
			const body = /<is\b[^>]*>([\s\S]*?)<\/is>/.exec(inner);
			return plainTextOf(body === null ? inner : body[1]);
		}

		// ── styles and values ────────────────────────────────────────────────────
		const DATE_BUILTIN = new Set([14, 15, 16, 17, 18, 19, 20, 21, 22, 27, 30, 36, 45, 46, 47, 50, 57]);
		/** Built-in number formats whose code matters to us; everything else stays unformatted. */
		const BUILTIN_CODES = new Map([
			[9, '0%'], [10, '0.00%'], [11, '0.00E+00'], [12, '# ?/?'], [13, '# ??/??'],
			[37, '#,##0 ;(#,##0)'], [38, '#,##0 ;[Red](#,##0)'], [39, '#,##0.00;(#,##0.00)'],
			[40, '#,##0.00;[Red](#,##0.00)'], [48, '##0.0E+0'], [49, '@'],
		]);
		const TIME_RE = /[hs]/i;

		/** Whether a number-format code renders a date/time (letters y m d h s outside literals). */
		function looksLikeDate(code) {
			if (typeof code !== 'string' || code === '' || code === 'General') return false;
			const bare = code.replace(/"[^"]*"/g, '').replace(/\[[^\]]*\]/g, '').replace(/\\./g, '');
			return /[ymdhs]/i.test(bare);
		}

		/**
		 * Read cell formats: number format per xf, bold per font.
		 * @param xml xl/styles.xml content, when present.
		 * @returns { formats: Map, xfs: [], fonts: [] }
		 */
		function parseStyles(xml) {
			const result = { formats: new Map(), xfs: [], fonts: [], fills: [] };
			if (xml === undefined || xml === '') return result;
			const numFmtRe = /<numFmt\b([^>]*?)\/?>/g;
			let match;
			while ((match = numFmtRe.exec(xml)) !== null) {
				const attrs = parseAttrs(match[1]);
				const id = Number(attrs.numFmtId);
				if (Number.isFinite(id)) result.formats.set(id, attrs.formatCode ?? '');
			}
			const fontsBody = /<fonts\b[^>]*>([\s\S]*?)<\/fonts>/.exec(xml);
			if (fontsBody !== null) {
				const fontRe = /<font\b([^>]*?)(?:\/>|>([\s\S]*?)<\/font>)/g;
				while ((match = fontRe.exec(fontsBody[1])) !== null) {
					const body = match[2] ?? '';
					const color = /<color\b([^>]*?)\/?>/.exec(body);
					result.fonts.push({
						bold: /<b\b[^>]*\/>|<b\b[^>]*>/i.test(body),
						color: color === null ? undefined : argbOf(parseAttrs(color[1]).rgb),
					});
				}
			}
			const fillsBody = /<fills\b[^>]*>([\s\S]*?)<\/fills>/.exec(xml);
			if (fillsBody !== null) {
				const fillRe = /<fill\b([^>]*?)(?:\/>|>([\s\S]*?)<\/fill>)/g;
				while ((match = fillRe.exec(fillsBody[1])) !== null) {
					const body = match[2] ?? '';
					const foreground = /<fgColor\b([^>]*?)\/?>/.exec(body);
					result.fills.push(foreground === null ? undefined : argbOf(parseAttrs(foreground[1]).rgb));
				}
			}
			const xfsBody = /<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(xml);
			if (xfsBody !== null) {
				const xfRe = /<xf\b([^>]*?)(?:\/>|>([\s\S]*?)<\/xf>)/g;
				while ((match = xfRe.exec(xfsBody[1])) !== null) {
					const attrs = parseAttrs(match[1]);
					const alignmentTag = /<alignment\b([^>]*?)\/?>/.exec(match[2] ?? '');
					const alignment = alignmentTag === null ? undefined : parseAttrs(alignmentTag[1]);
					result.xfs.push({
						numFmtId: Number(attrs.numFmtId ?? 0),
						fontId: Number(attrs.fontId ?? 0),
						fillId: Number(attrs.fillId ?? 0),
						wrap: alignment !== undefined && alignment.wrapText === '1',
						align: alignment?.horizontal,
					});
				}
			}
			return result;
		}

		/** #RRGGBB from an ARGB value such as FF1F4E79, or undefined when unusable. */
		function argbOf(value) {
			if (typeof value !== 'string' || /^[0-9a-fA-F]{6,8}$/.test(value) === false) return undefined;
			const hex = value.length === 8 ? value.slice(2) : value;
			if (hex.toLowerCase() === 'ffffff' || hex.toLowerCase() === '000000') return undefined;
			return '#' + hex;
		}

		/** Classify one cell's presentation (or null when the style is absent). */
		function cellFormat(styles, styleIndex) {
			const xf = styles.xfs[styleIndex];
			if (xf === undefined) return null;
			const custom = styles.formats.get(xf.numFmtId);
			const code = custom ?? BUILTIN_CODES.get(xf.numFmtId) ?? '';
			const date = DATE_BUILTIN.has(xf.numFmtId) || looksLikeDate(code);
			const time = date && TIME_RE.test(code.replace(/"[^"]*"/g, ''));
			const font = styles.fonts[xf.fontId];
			const fill = styles.fills[xf.fillId];
			return {
				date,
				time,
				percent: !date && code.indexOf('%') >= 0,
				bold: font !== undefined && font.bold === true,
				color: font?.color,
				fill: fill === undefined || fill === '#' ? undefined : fill,
				wrap: xf.wrap === true,
				align: xf.align,
			};
		}

		function pad2(value) {
			return String(value).padStart(2, '0');
		}

		/** Render an Excel serial date (1900 date system) as ISO-ish text. */
		function formatDate(serial, withTime) {
			const days = Math.floor(serial);
			const fraction = serial - days;
			const ms = Math.round((days - 25569) * 86400000) + Math.round(fraction * 86400000);
			const date = new Date(ms);
			if (Number.isNaN(date.getTime())) return String(serial);
			const day = `${date.getUTCFullYear()}-${pad2(date.getUTCMonth() + 1)}-${pad2(date.getUTCDate())}`;
			return withTime ? `${day} ${pad2(date.getUTCHours())}:${pad2(date.getUTCMinutes())}` : day;
		}

		function formatNumber(value) {
			if (!Number.isFinite(value)) return String(value);
			if (Number.isInteger(value)) return String(value);
			return String(Math.round(value * 1e6) / 1e6);
		}

		/**
		 * Resolve one cell to display text.
		 * @returns { text: string, numeric: boolean }
		 */
		function cellValue(type, inner, styleIndex, shared, styles) {
			if (type === 's') {
				const at = Number(vTag(inner));
				return { text: Number.isFinite(at) ? (shared[at] ?? '') : '', numeric: false };
			}
			if (type === 'inlineStr') return { text: inlineText(inner), numeric: false };
			if (type === 'str' || type === 'e') return { text: vTag(inner) ?? '', numeric: false };
			if (type === 'b') return { text: vTag(inner) === '1' ? 'TRUE' : 'FALSE', numeric: false };
			const raw = vTag(inner);
			if (raw === undefined || raw === '') return { text: '', numeric: false };
			const number = Number(raw);
			if (!Number.isFinite(number)) return { text: raw, numeric: false };
			const format = cellFormat(styles, styleIndex);
			if (format !== null && format.date) return { text: formatDate(number, format.time), numeric: false };
			if (format !== null && format.percent) return { text: (Math.round(number * 1000000) / 10000) + '%', numeric: true };
			return { text: formatNumber(number), numeric: true };
		}

		// ── worksheets ───────────────────────────────────────────────────────────
		const MAX_ROWS = 5000;
		const MAX_COLS = 200;
		const MAX_CELLS = 150000;

		/** Column index from a cell reference such as "AB12". */
		function colIndexOf(ref) {
			let index = 0;
			let seen = false;
			for (let at = 0; at < ref.length; at++) {
				const code = ref.charCodeAt(at);
				if (code >= 65 && code <= 90) index = index * 26 + (code - 64);
				else if (code >= 97 && code <= 122) index = index * 26 + (code - 96);
				else break;
				seen = true;
			}
			return seen ? index - 1 : -1;
		}

		/** Spreadsheet column label for a zero-based index. */
		function colLabel(index) {
			let left = index + 1;
			let out = '';
			while (left > 0) {
				const rem = (left - 1) % 26;
				out = String.fromCharCode(65 + rem) + out;
				left = Math.floor((left - 1) / 26);
			}
			return out;
		}

		function parseSharedStrings(xml) {
			if (xml === undefined || xml === '') return [];
			const out = [];
			const re = /<si\b([^>]*?)(?:\/>|>([\s\S]*?)<\/si>)/g;
			let match;
			while ((match = re.exec(xml)) !== null) out.push(plainTextOf(match[2] ?? ''));
			return out;
		}

		/** Column pixel width from an OOXML character-unit width. */
		function columnPixels(width) {
			if (!Number.isFinite(width) || width <= 0) return undefined;
			return Math.max(26, Math.min(480, Math.round(width * 7 + 5)));
		}

		/** Row/column pair from a cell or range reference such as "AB12". */
		function cellRefOf(ref) {
			if (typeof ref !== 'string') return undefined;
			const column = colIndexOf(ref);
			const digits = /(\d+)$/.exec(ref);
			if (column < 0 || digits === null) return undefined;
			return { r: Number(digits[1]), c: column };
		}

		/**
		 * Parse one worksheet into rows, column widths, row heights, and merges.
		 * @returns { rows, cols, colWidths, rowHeights, merges, truncated }
		 */
		function parseSheetXml(xml, shared, styles, budget) {
			const rows = [];
			const rowHeights = new Map();
			const colWidths = new Map();
			const merges = [];
			let cols = 0;
			let truncated = false;

			const colsBody = /<cols\b[^>]*>([\s\S]*?)<\/cols>/.exec(xml);
			if (colsBody !== null) {
				const colRe = /<col\b([^>]*?)\/?>/g;
				let colMatch;
				while ((colMatch = colRe.exec(colsBody[1])) !== null) {
					const attrs = parseAttrs(colMatch[1]);
					const from = Number(attrs.min);
					const to = Number(attrs.max);
					const pixels = columnPixels(Number(attrs.width));
					if (!Number.isFinite(from) || !Number.isFinite(to) || pixels === undefined) continue;
					for (let at = from; at <= Math.min(to, MAX_COLS); at++) colWidths.set(at - 1, pixels);
				}
			}

			const mergesBody = /<mergeCells\b[^>]*>([\s\S]*?)<\/mergeCells>/.exec(xml);
			if (mergesBody !== null) {
				const mergeRe = /<mergeCell\b([^>]*?)\/?>/g;
				let mergeMatch;
				while ((mergeMatch = mergeRe.exec(mergesBody[1])) !== null) {
					const parts = String(parseAttrs(mergeMatch[1]).ref ?? '').split(':');
					if (parts.length !== 2) continue;
					const start = cellRefOf(parts[0]);
					const end = cellRefOf(parts[1]);
					if (start === undefined || end === undefined) continue;
					if (end.r < start.r || end.c < start.c) continue;
					if (end.r === start.r && end.c === start.c) continue;
					if (start.c >= MAX_COLS) continue;
					merges.push({ r1: start.r, c1: start.c, r2: end.r, c2: end.c });
					if (end.c + 1 > cols) cols = Math.min(end.c + 1, MAX_COLS);
				}
			}

			const rowRe = /<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g;
			let rowMatch;
			while ((rowMatch = rowRe.exec(xml)) !== null) {
				if (rows.length >= MAX_ROWS) {
					truncated = true;
					break;
				}
				const rowAttrs = parseAttrs(rowMatch[1]);
				const rowNumber = Number(rowAttrs.r ?? rows.length + 1);
				const height = Number(rowAttrs.ht);
				if (Number.isFinite(height) && height > 0) rowHeights.set(rowNumber, Math.round(height * 4 / 3));
				const body = rowMatch[2] ?? '';
				const cells = [];
				if (body !== '') {
					const cellRe = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
					let cellMatch;
					while ((cellMatch = cellRe.exec(body)) !== null) {
						const attrs = parseAttrs(cellMatch[1]);
						const col = colIndexOf(attrs.r ?? '');
						if (col < 0) continue;
						if (col >= MAX_COLS) {
							truncated = true;
							continue;
						}
						if (budget.cells >= MAX_CELLS) {
							budget.exhausted = true;
							truncated = true;
							break;
						}
						const styleIndex = Number(attrs.s ?? 0);
						const value = cellValue(attrs.t, cellMatch[2] ?? '', styleIndex, shared, styles);
						if (value.text === '') continue;
						budget.cells += 1;
						const format = cellFormat(styles, styleIndex);
						cells.push({
							c: col,
							v: value.text,
							numeric: value.numeric,
							bold: format !== null && format.bold,
							color: format?.color,
							fill: format?.fill,
							wrap: format?.wrap === true,
							align: format?.align,
							dateFormat: format?.date === true,
							formula: /<f\b/.test(cellMatch[2] ?? ''),
						});
						if (col + 1 > cols) cols = col + 1;
					}
				}
				if (cells.length > 0) rows.push({ r: Number.isFinite(rowNumber) ? rowNumber : rows.length + 1, cells });
			}
			return { rows, cols, colWidths, rowHeights, merges, truncated };
		}

		/** Resolve a sheet's part name from its workbook relationship target. */
		function resolveSheetPath(rid, rels) {
			const target = rid === undefined ? undefined : rels.get(rid);
			if (target === undefined) return undefined;
			if (target.startsWith('/')) return target.slice(1);
			return ('xl/' + target).replace(/\/\.\//g, '/');
		}

		/**
		 * Read every worksheet of an OOXML workbook (.xlsx, .xlsm, .xltx, .xltm).
		 * @param bytes complete file bytes.
		 * @returns { sheets: [{ name, rows, cols, truncated, missing? }], truncated }
		 */
		async function parseWorkbook(bytes) {
			const zip = await openZip(bytes);
			const workbookXml = await zip.text('xl/workbook.xml');
			if (workbookXml === undefined) throw new Error('workbook.xml is missing');
			const relsXml = await zip.text('xl/_rels/workbook.xml.rels');
			const rels = new Map();
			if (relsXml !== undefined) {
				const relRe = /<Relationship\b([^>]*?)\/?>/g;
				let relMatch;
				while ((relMatch = relRe.exec(relsXml)) !== null) {
					const attrs = parseAttrs(relMatch[1]);
					if (attrs.Id && attrs.Target) rels.set(attrs.Id, attrs.Target);
				}
			}
			const declared = [];
			const sheetRe = /<sheet\b([^>]*?)\/?>/g;
			let sheetMatch;
			while ((sheetMatch = sheetRe.exec(workbookXml)) !== null) {
				const attrs = parseAttrs(sheetMatch[1]);
				if (attrs.name === undefined) continue;
				declared.push({ name: attrs.name, rid: attrs['r:id'] ?? attrs.id });
			}
			const shared = parseSharedStrings(await zip.text('xl/sharedStrings.xml'));
			const styles = parseStyles(await zip.text('xl/styles.xml'));
			const budget = { cells: 0, exhausted: false };
			const sheets = [];
			for (const sheet of declared) {
				if (budget.exhausted) {
					sheets.push({ name: sheet.name, rows: [], cols: 0, truncated: true, missing: true });
					continue;
				}
				const path = resolveSheetPath(sheet.rid, rels);
				const xml = path === undefined ? undefined : await zip.text(path);
				if (xml === undefined) {
					sheets.push({ name: sheet.name, rows: [], cols: 0, truncated: false, missing: true });
					continue;
				}
				sheets.push({ name: sheet.name, ...parseSheetXml(xml, shared, styles, budget) });
			}
			return { sheets, truncated: budget.exhausted };
		}

		// ── binary inspection ────────────────────────────────────────────────────
		/** Hex plus printable ASCII for the first bytes of a file. */
		function hexPreview(bytes, limit) {
			const length = Math.min(bytes.length, limit ?? 256);
			const lines = [];
			for (let at = 0; at < length; at += 16) {
				const slice = bytes.subarray(at, Math.min(at + 16, length));
				const hex = [...slice].map((byte) => byte.toString(16).padStart(2, '0')).join(' ').padEnd(47, ' ');
				let ascii = '';
				for (const byte of slice) ascii += byte >= 32 && byte < 127 ? String.fromCharCode(byte) : '.';
				lines.push(`${at.toString(16).padStart(6, '0')}  ${hex}  ${ascii}`);
			}
			return lines.join('\n');
		}

		/** Name the container a file starts like, for the binary file card. */
		function sniffKind(bytes) {
			const at = (offset, expected) => expected.every((byte, index) => bytes[offset + index] === byte);
			if (bytes.length >= 4 && at(0, [0x50, 0x4b, 0x03, 0x04])) return 'zip / OOXML';
			if (bytes.length >= 5 && at(0, [0x25, 0x50, 0x44, 0x46, 0x2d])) return 'PDF';
			if (bytes.length >= 8 && at(0, [0x89, 0x50, 0x4e, 0x47])) return 'PNG';
			if (bytes.length >= 3 && at(0, [0xff, 0xd8, 0xff])) return 'JPEG';
			if (bytes.length >= 4 && at(0, [0xd0, 0xcf, 0x11, 0xe0])) return 'OLE2 (legacy Office)';
			if (bytes.length >= 16 && at(0, [0x53, 0x51, 0x4c, 0x69, 0x74, 0x65, 0x20, 0x66])) return 'SQLite';
			if (bytes.length >= 2 && at(0, [0x1f, 0x8b])) return 'gzip';
			if (bytes.length >= 6 && at(0, [0x37, 0x7a, 0xbc, 0xaf, 0x27, 0x1c])) return '7z';
			if (bytes.length >= 4 && at(0, [0x52, 0x61, 0x72, 0x21])) return 'RAR';
			if (bytes.length >= 2 && at(0, [0x4d, 0x5a])) return 'Windows executable';
			if (bytes.length >= 4 && at(0, [0x00, 0x01, 0x00, 0x00])) return 'TrueType/OpenType font';
			if (bytes.length >= 4 && at(0, [0x4f, 0x54, 0x54, 0x4f])) return 'OpenType font';
			return 'binary';
		}

		/** Human-readable byte count. */
		function formatBytes(size) {
			if (!Number.isFinite(size) || size < 0) return String(size);
			if (size < 1024) return `${size} B`;
			if (size < 1024 * 1024) return `${(size / 1024).toFixed(1)} KB`;
			return `${(size / 1024 / 1024).toFixed(1)} MB`;
		}

		const core = {
			openZip, parseWorkbook, colLabel, colIndexOf, hexPreview, sniffKind, formatBytes,
			formatDate, formatNumber, parseStyles, looksLikeDate,
		};
		// #endregion CORE-BEGIN

		// ── telemetry: the Host half records these for verification ──────────────
		const reported = new Set();
		function report(event) {
			const stage = String(event && event.stage);
			if (reported.has(stage)) return;
			reported.add(stage);
			try {
				const body = JSON.stringify({ version: VERSION, ...event });
				fetch('/preview-plus/log', {
					method: 'POST',
					headers: { 'content-type': 'application/json' },
					body,
					keepalive: true,
				}).catch(() => {});
			} catch (error) {
				void error;
			}
		}

		// ── dictionaries ─────────────────────────────────────────────────────────
		const DICT = {
			zh: {
				'loading': '读取中...',
				'empty': '没有可显示的内容',
				'failed': '读取失败：{message}',
				'unsupported': '这个格式需要点右上角「打开」用本机程序看',
				'spreadsheet.title': '表格',
				'media.title': '影音',
				'archive.title': '压缩包',
				'binary.title': '文件信息',
				'sheet.empty': '这个工作表是空的',
				'sheet.truncated': '内容较多，仅显示前 {rows} 行、{cols} 列',
				'sheet.missing': '这个工作表读不出来',
				'sheet.none': '工作簿里没有可显示的工作表',
				'edit.dirty': '{count} 格已改，未保存',
				'edit.save': '保存',
				'edit.saveCopy': '另存副本',
				'edit.discard': '放弃修改',
				'edit.noPath': '这个标签拿不到文件绝对路径，只能看不能存',
				'save.working': '保存中...',
				'save.done': '已保存',
				'save.backup': '已保存，备份：{path}',
				'save.copied': '已另存：{path}',
				'save.failed': '保存失败',
				'archive.count': '共 {count} 个文件',
				'archive.name': '文件',
				'archive.size': '大小',
				'binary.size': '大小',
				'binary.kind': '类型',
				'binary.head': '开头字节',
			},
			en: {
				'loading': 'Reading...',
				'empty': 'Nothing to display',
				'failed': 'Read failed: {message}',
				'unsupported': 'This format needs the Open button in the toolbar',
				'spreadsheet.title': 'Spreadsheet',
				'media.title': 'Media',
				'archive.title': 'Archive',
				'binary.title': 'File info',
				'sheet.empty': 'This worksheet is empty',
				'sheet.truncated': 'Showing the first {rows} rows and {cols} columns only',
				'sheet.missing': 'This worksheet could not be read',
				'sheet.none': 'The workbook has no readable worksheet',
				'edit.dirty': '{count} changed, not saved',
				'edit.save': 'Save',
				'edit.saveCopy': 'Save a copy',
				'edit.discard': 'Discard',
				'edit.noPath': 'No absolute path for this tab, read-only',
				'save.working': 'Saving...',
				'save.done': 'Saved',
				'save.backup': 'Saved. Backup: {path}',
				'save.copied': 'Saved a copy: {path}',
				'save.failed': 'Save failed',
				'archive.count': '{count} entries',
				'archive.name': 'Name',
				'archive.size': 'Size',
				'binary.size': 'Size',
				'binary.kind': 'Kind',
				'binary.head': 'Leading bytes',
			},
		};

		/** Grid line and header colours of a light spreadsheet surface. */
		const SHEET = {
			grid: '#d7d7d7',
			headerBg: '#f3f3f3',
			headerText: '#5b5b5b',
			surface: '#ffffff',
			text: '#1f1f1f',
		};

		// ── shared styles (theme-neutral; the grid area is a light sheet) ────────
		const S = {
			note: { padding: '12px 14px', fontSize: '12px', lineHeight: 1.7, opacity: 0.72 },
			fail: { padding: '14px', fontSize: '13px', lineHeight: 1.7, opacity: 0.8 },
			workbook: { display: 'flex', flexDirection: 'column', minHeight: 0 },
			bottom: {
				position: 'sticky', bottom: 0, zIndex: 3, display: 'flex', alignItems: 'center',
				gap: '8px', padding: '4px 8px', background: SHEET.headerBg,
				borderTop: `1px solid ${SHEET.grid}`, colorScheme: 'light',
			},
			tabStrip: { display: 'flex', gap: '2px', flex: '1 1 auto', minWidth: 0, overflowX: 'auto' },
			tab: {
				padding: '3px 10px', fontSize: '12px', font: 'inherit', background: 'transparent',
				border: '1px solid transparent', borderRadius: '4px 4px 0 0', color: SHEET.headerText,
				cursor: 'pointer', whiteSpace: 'nowrap',
			},
			tabActive: { background: SHEET.surface, borderColor: SHEET.grid, color: SHEET.text, fontWeight: 600 },
			actions: { display: 'flex', alignItems: 'center', gap: '6px', flex: '0 0 auto' },
			status: { fontSize: '12px', color: SHEET.headerText, maxWidth: '360px', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' },
			button: {
				padding: '3px 10px', fontSize: '12px', font: 'inherit', background: SHEET.surface,
				color: SHEET.text, border: `1px solid ${SHEET.grid}`, borderRadius: '4px', cursor: 'pointer',
			},
			primary: { background: '#2f6f4e', borderColor: '#2f6f4e', color: '#ffffff' },
			badge: {
				fontSize: '12px', color: '#8a5a12', background: '#fdf3d8', border: '1px solid #f0dca8',
				borderRadius: '10px', padding: '1px 8px', whiteSpace: 'nowrap',
			},
			scroll: { overflow: 'auto', padding: '0 0 12px', background: SHEET.surface, colorScheme: 'light' },
			table: {
				borderCollapse: 'separate', borderSpacing: 0, fontSize: '12px',
				fontFamily: 'var(--dsw-font, sans-serif)', color: SHEET.text,
				fontVariantNumeric: 'tabular-nums', background: SHEET.surface,
			},
			colHead: {
				position: 'sticky', top: 0, zIndex: 2, background: SHEET.headerBg,
				borderRight: `1px solid ${SHEET.grid}`, borderBottom: `1px solid ${SHEET.grid}`,
				padding: '2px 4px', fontSize: '11px', fontWeight: 500, color: SHEET.headerText,
				textAlign: 'center', overflow: 'hidden',
			},
			rowHead: {
				position: 'sticky', left: 0, zIndex: 2, background: SHEET.headerBg,
				borderRight: `1px solid ${SHEET.grid}`, borderBottom: `1px solid ${SHEET.grid}`,
				padding: '1px 4px', fontSize: '11px', fontWeight: 500, color: SHEET.headerText,
				textAlign: 'right', width: 44, minWidth: 44, overflow: 'hidden',
			},
			corner: {
				position: 'sticky', top: 0, left: 0, zIndex: 3, background: SHEET.headerBg,
				borderRight: `1px solid ${SHEET.grid}`, borderBottom: `1px solid ${SHEET.grid}`,
				width: 44, minWidth: 44,
			},
			cell: {
				borderRight: `1px solid ${SHEET.grid}`, borderBottom: `1px solid ${SHEET.grid}`,
				padding: '1px 4px', verticalAlign: 'top', overflow: 'hidden', lineHeight: 1.45,
			},
			mono: {
				fontFamily: 'ui-monospace, SFMono-Regular, Menlo, Consolas, monospace',
				fontSize: '12px', whiteSpace: 'pre', overflowX: 'auto', margin: 0, lineHeight: 1.5,
			},
			card: { padding: '14px 16px', fontSize: '13px', lineHeight: 1.9 },
			key: { display: 'inline-block', minWidth: '72px', opacity: 0.6 },
		};

		/** Error boundary so a body defect degrades to a line, never a blank panel. */
		class Safe extends React.Component {
			constructor(props) {
				super(props);
				this.state = { error: null };
			}

			static getDerivedStateFromError(error) {
				return { error };
			}

			render() {
				if (this.state.error !== null) {
					return h('p', { style: S.fail }, this.props.t('failed', { message: String(this.state.error.message ?? this.state.error) }));
				}
				return this.props.children;
			}
		}

		/** Suffix of the previewed file, taken from the tab's resource address. */
		function suffixOf(address) {
			if (typeof address !== 'string') return '';
			const clean = address.split('?')[0].split('#')[0];
			const at = clean.lastIndexOf('.');
			return at < 0 ? '' : clean.slice(at + 1).toLowerCase();
		}

		function bytesOf(props) {
			const content = props.content;
			return content !== undefined && content.kind === 'bytes' ? content.data : undefined;
		}

		/** Absolute path of the previewed file, when the tab address carries one. */
		function absolutePathOf(address) {
			if (typeof address !== 'string') return undefined;
			const at = address.indexOf('://');
			const rest = at < 0 ? address : address.slice(at + 3);
			const parts = rest.split('/');
			if (parts.length < 3) return undefined;
			let path;
			try {
				path = decodeURIComponent(parts.slice(2).join('/'));
			} catch {
				path = parts.slice(2).join('/');
			}
			path = path.split('?')[0];
			return /^[A-Za-z]:[\\/]/.test(path) || path.startsWith('/') ? path : undefined;
		}

		/** Hex SHA-256 of the loaded bytes, used as the save route's conflict token. */
		async function sha256Hex(data) {
			if (typeof crypto === 'undefined' || crypto.subtle === undefined) return undefined;
			try {
				const digest = await crypto.subtle.digest('SHA-256', data);
				return [...new Uint8Array(digest)].map((byte) => byte.toString(16).padStart(2, '0')).join('');
			} catch {
				return undefined;
			}
		}

		/** Serial day number of an ISO date (1900 date system), or undefined. */
		function serialOfDate(text) {
			const match = /^(\d{4})-(\d{1,2})-(\d{1,2})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?$/.exec(text.trim());
			if (match === null) return undefined;
			const [, year, month, day, hour, minute, second] = match;
			const stamp = Date.UTC(Number(year), Number(month) - 1, Number(day), Number(hour ?? 0), Number(minute ?? 0), Number(second ?? 0));
			const serial = stamp / 86400000 + 25569;
			return Number.isFinite(serial) ? Math.round(serial * 86400) / 86400 : undefined;
		}

		/** What an edited cell should store: a date serial, a number, or text. */
		function editKind(text, cell) {
			const trimmed = text.trim();
			if (trimmed === '') return { kind: 'text', value: '' };
			if (cell?.dateFormat === true) {
				const serial = serialOfDate(trimmed);
				if (serial !== undefined) return { kind: 'number', value: String(serial) };
			}
			const numeric = trimmed.replaceAll(',', '');
			if (/^[-+]?(\d+(\.\d+)?|\.\d+)$/.test(numeric)) return { kind: 'number', value: numeric };
			return { kind: 'text', value: text };
		}

		// ── spreadsheet body ─────────────────────────────────────────────────────
		const MAX_DRAWN_ROWS = 1200;
		const MAX_DRAWN_COLS = 80;

		const columnWidth = (sheet, col) => sheet.colWidths.get(col) ?? 80;
		const rowHeight = (sheet, row) => sheet.rowHeights.get(row);

		/** Rough rendered width of a string; CJK glyphs take a full em, Latin about half. */
		function textPixelWidth(text) {
			let width = 0;
			for (const character of text) width += character.codePointAt(0) > 0x2e80 ? 12 : 6.6;
			return width;
		}

		/**
		 * Draw one worksheet as an Excel-like grid: fixed column widths, row
		 * heights from the file, merged ranges, fills, font colours, and editable
		 * cells. `api` supplies the draft values and the edit callbacks.
		 */
		function renderSheetTable(sheet, t, api) {
			const cols = Math.max(1, Math.min(sheet.cols, MAX_DRAWN_COLS));
			let firstRow = sheet.rows.length > 0 ? sheet.rows[0].r : 1;
			let lastRow = sheet.rows.length > 0 ? sheet.rows[sheet.rows.length - 1].r : firstRow;
			for (const merge of sheet.merges) lastRow = Math.max(lastRow, merge.r2);
			const visible = Math.min(lastRow - firstRow + 1, MAX_DRAWN_ROWS);
			const endRow = firstRow + visible - 1;
			const byRow = new Map(sheet.rows.map((row) => [row.r, row]));

			// Merge anchors get a span; every other covered cell is skipped.
			const anchors = new Map();
			const covered = new Set();
			for (const merge of sheet.merges) {
				if (merge.r1 < firstRow || merge.r1 > endRow) continue;
				if (merge.c1 >= cols) continue;
				const rowSpan = Math.min(merge.r2, endRow) - merge.r1 + 1;
				const colSpan = Math.min(merge.c2, cols - 1) - merge.c1 + 1;
				if (rowSpan < 1 || colSpan < 1) continue;
				anchors.set(`${merge.r1}:${merge.c1}`, { rowSpan, colSpan });
				for (let r = merge.r1; r <= merge.r1 + rowSpan - 1; r++) {
					for (let c = merge.c1; c <= merge.c1 + colSpan - 1; c++) {
						if (r === merge.r1 && c === merge.c1) continue;
						covered.add(`${r}:${c}`);
					}
				}
			}

			const head = h('tr', { key: 'head' },
				h('th', { key: 'corner', style: S.corner }),
				...Array.from({ length: cols }, (_, col) => h('th', {
					key: col,
					style: { ...S.colHead, width: columnWidth(sheet, col), minWidth: columnWidth(sheet, col) },
				}, core.colLabel(col))));

			let tableWidth = 44;
			for (let col = 0; col < cols; col++) tableWidth += columnWidth(sheet, col);
			const grid = h('table', { style: { ...S.table, tableLayout: 'fixed', width: tableWidth } },
				h('colgroup', null,
					h('col', { key: 'gutter', style: { width: 44 } }),
					...Array.from({ length: cols }, (_, col) => h('col', { key: col, style: { width: columnWidth(sheet, col) } }))),
				h('thead', null, head),
				h('tbody', null, Array.from({ length: visible }, (_, offset) => {
					const rowNumber = firstRow + offset;
					const row = byRow.get(rowNumber);
					const byCol = new Map((row?.cells ?? []).map((cell) => [cell.c, cell]));
					const height = rowHeight(sheet, rowNumber);
					const cells = [];
					for (let col = 0; col < cols; col++) {
						const key = `${rowNumber}:${col}`;
						if (covered.has(key)) continue;
						const anchor = anchors.get(key);
						const cell = byCol.get(col);
						const span = anchor === undefined ? null : { rowSpan: anchor.rowSpan, colSpan: anchor.colSpan };
						const spanCols = anchor === undefined ? 1 : anchor.colSpan;
						let available = -8;
						for (let at = col; at < Math.min(col + spanCols, cols); at++) available += columnWidth(sheet, at);
						const shown = api.valueOf(rowNumber, col, cell);
						// The file's wrap flag wins; text that plainly cannot fit wraps too,
						// because a preview that hides the number is worse than a tall row.
						const wraps = shown.wrap === true || (shown.text !== '' && textPixelWidth(shown.text) > available);
						const editable = shown.editable && api.canEdit;
						const style = {
							...S.cell,
							...(shown.fill === undefined ? null : { background: shown.fill }),
							...(shown.color === undefined ? null : { color: shown.color }),
							fontWeight: shown.bold === true ? 600 : 400,
							textAlign: shown.align === 'center' ? 'center'
								: shown.align === 'right' || (shown.numeric === true && shown.align !== 'left') ? 'right' : 'left',
							whiteSpace: wraps ? 'pre-wrap' : 'pre',
							...(editable ? { cursor: 'text' } : null),
							...(shown.dirty === true ? { boxShadow: 'inset 0 0 0 1px #c8871f' } : null),
						};
						const focusCell = (targetRow, targetCol) => {
							const next = grid.querySelector(`td[data-r="${targetRow}"][data-c="${targetCol}"]`);
							if (next !== null) next.focus();
						};
						cells.push(h('td', {
							key: col,
							...(span ?? {}),
							style,
							'data-r': rowNumber,
							'data-c': col,
							contentEditable: editable,
							suppressContentEditableWarning: true,
							...(shown.text === '' ? null : { title: shown.text }),
							onBlur: editable
								? (event) => { api.commit(rowNumber, col, event.currentTarget.textContent ?? '', cell); }
								: undefined,
							onPaste: editable
								? (event) => {
									const text = event.clipboardData?.getData('text/plain');
									if (typeof text !== 'string' || text === '') return;
									const lines = text.replace(/\r\n?/g, '\n').split('\n');
									if (lines.length === 1 && lines[0].indexOf('\t') < 0) return;
									event.preventDefault();
									if (lines.length > 1 && lines[lines.length - 1] === '') lines.pop();
									api.pasteBlock(rowNumber, col, lines.map((line) => line.split('\t')));
								}
								: undefined,
							onKeyDown: editable
								? (event) => {
									if (event.key === 'Enter') {
										event.preventDefault();
										api.commit(rowNumber, col, event.currentTarget.textContent ?? '', cell);
										focusCell(rowNumber + 1, col);
									} else if (event.key === 'Tab') {
										event.preventDefault();
										api.commit(rowNumber, col, event.currentTarget.textContent ?? '', cell);
										focusCell(rowNumber, col + 1);
									} else if (event.key === 'Escape') {
										event.preventDefault();
										event.currentTarget.textContent = shown.text;
										event.currentTarget.blur();
									}
								}
								: undefined,
						}, shown.text));
					}
					return h('tr', { key: rowNumber, style: height === undefined ? null : { height } },
						h('th', { key: 'gutter', style: S.rowHead }, String(rowNumber)),
						...cells);
				})));
			const notes = [];
			if (lastRow - firstRow + 1 > visible || sheet.cols > MAX_DRAWN_COLS) {
				notes.push(t('sheet.truncated', { rows: MAX_DRAWN_ROWS, cols: MAX_DRAWN_COLS }));
			}
			return h('div', null,
				h('div', { style: S.scroll }, grid),
				notes.length > 0 ? h('p', { style: S.note }, notes.join(' · ')) : null);
		}

		function SpreadsheetBody(props) {
			const data = bytesOf(props);
			const t = props.t;
			const path = absolutePathOf(props.resourceAddress);
			const [state, setState] = React.useState({ status: data === undefined ? 'empty' : 'loading' });
			const [active, setActive] = React.useState(0);
			const [edits, setEdits] = React.useState(() => new Map());
			const [status, setStatus] = React.useState(null);
			const [saving, setSaving] = React.useState(false);
			const hashRef = React.useRef(undefined);
			React.useEffect(() => {
				if (data === undefined) {
					setState({ status: 'empty' });
					return undefined;
				}
				let alive = true;
				setState({ status: 'loading' });
				setEdits(new Map());
				setStatus(null);
				hashRef.current = undefined;
				sha256Hex(data).then((hash) => { if (alive) hashRef.current = hash; });
				core.parseWorkbook(data).then((book) => {
					if (!alive) return;
					setActive(0);
					setState({ status: 'ready', book });
					report({ stage: 'spreadsheet-parsed', sheets: book.sheets.length });
				}, (error) => {
					if (!alive) return;
					const message = String((error && error.message) ?? error);
					setState({ status: 'error', message });
					report({ stage: 'spreadsheet-failed', message });
				});
				return () => { alive = false; };
			}, [data]);
			if (state.status === 'loading') return h('p', { style: S.note }, t('loading'));
			if (state.status === 'empty') return h('p', { style: S.note }, t('empty'));
			if (state.status === 'error') return h('p', { style: S.fail }, t('failed', { message: state.message }));
			const book = state.book;
			if (book.sheets.length === 0) return h('p', { style: S.note }, t('sheet.none'));
			const index = Math.min(active, book.sheets.length - 1);
			const sheet = book.sheets[index];
			const cellAt = (row, col) => sheet.rows.find((entry) => entry.r === row)?.cells.find((cell) => cell.c === col);
			const keyOf = (row, col) => `${sheet.name}\u0000${row}:${col}`;

			const putEdit = (target, row, col, text, cell) => {
				const original = cell?.v ?? '';
				if (text === original) target.delete(keyOf(row, col));
				else {
					const kind = editKind(text, cell);
					target.set(keyOf(row, col), { sheet: sheet.name, r: row, c: col, kind: kind.kind, value: kind.value, text });
				}
			};
			const api = {
				canEdit: path !== undefined,
				valueOf: (row, col, cell) => {
					const edit = edits.get(keyOf(row, col));
					return {
						text: edit === undefined ? (cell?.v ?? '') : edit.text,
						numeric: edit === undefined ? cell?.numeric === true : edit.kind === 'number',
						align: cell?.align,
						bold: cell?.bold === true,
						fill: cell?.fill,
						color: cell?.color,
						wrap: cell?.wrap === true,
						dirty: edit !== undefined,
						editable: path !== undefined && cell?.formula !== true,
					};
				},
				commit: (row, col, text, cell) => {
					if (path === undefined) return;
					setEdits((previous) => {
						const next = new Map(previous);
						putEdit(next, row, col, text, cell);
						return next;
					});
				},
				pasteBlock: (row, col, block) => {
					if (path === undefined) return;
					setEdits((previous) => {
						const next = new Map(previous);
						block.forEach((line, down) => line.forEach((text, right) => {
							putEdit(next, row + down, col + right, text, cellAt(row + down, col + right));
						}));
						return next;
					});
					setStatus(null);
				},
			};

			const save = async (mode) => {
				if (path === undefined || edits.size === 0 || saving) return;
				setSaving(true);
				setStatus({ tone: 'info', text: t('save.working') });
				try {
					const response = await fetch('/preview-plus/save', {
						method: 'POST',
						headers: { 'content-type': 'application/json' },
						body: JSON.stringify({
							path,
							sha256: hashRef.current,
							mode,
							edits: [...edits.values()].map((edit) => ({ sheet: edit.sheet, r: edit.r, c: edit.c, kind: edit.kind, value: edit.value })),
						}),
					});
					const result = await response.json().catch(() => ({}));
					if (response.ok !== true || result.ok !== true) {
						const message = String(result.message ?? t('save.failed'));
						setStatus({ tone: 'error', text: message });
						report({ stage: 'save-failed', status: response.status, message });
						return;
					}
					setEdits(new Map());
					if (typeof result.sha256 === 'string') hashRef.current = result.sha256;
					setStatus({
						tone: 'ok',
						text: mode === 'copy'
							? t('save.copied', { path: result.path })
							: (result.backup === undefined ? t('save.done') : t('save.backup', { path: result.backup })),
					});
					report({ stage: 'saved', mode, changed: result.changed });
				} catch (error) {
					setStatus({ tone: 'error', text: t('save.failed') });
					report({ stage: 'save-failed', message: String((error && error.message) ?? error) });
				} finally {
					setSaving(false);
				}
			};

			const tabs = book.sheets.map((entry, at) => h('button', {
				key: entry.name + at,
				type: 'button',
				style: { ...S.tab, ...(at === index ? S.tabActive : null) },
				onClick: () => { setActive(at); },
				title: entry.name,
			}, entry.name));
			const bar = h('div', { style: S.bottom, 'data-preview-plus-bar': 'edit' },
				h('div', { style: S.tabStrip }, ...tabs),
				h('div', { style: S.actions },
					status === null ? null : h('span', {
						style: { ...S.status, ...(status.tone === 'error' ? { color: '#b42318' } : null) },
						'data-preview-plus-status': status.tone,
					}, status.text),
					edits.size === 0 ? null : h('span', { style: S.badge, 'data-preview-plus-dirty': String(edits.size) },
						t('edit.dirty', { count: edits.size })),
					h('button', {
						type: 'button', style: S.button, disabled: edits.size === 0 || saving,
						onClick: () => { setEdits(new Map()); setStatus(null); },
					}, t('edit.discard')),
					h('button', {
						type: 'button', style: S.button, disabled: edits.size === 0 || saving || path === undefined,
						onClick: () => { save('copy'); },
					}, t('edit.saveCopy')),
					h('button', {
						type: 'button', style: { ...S.button, ...S.primary }, disabled: edits.size === 0 || saving || path === undefined,
						onClick: () => { save('inplace'); },
					}, t('edit.save')),
					path === undefined ? h('span', { style: S.status }, t('edit.noPath')) : null));
			if (sheet.missing === true) return h('div', null, h('p', { style: S.note }, t('sheet.missing')), bar);
			if (sheet.rows.length === 0) return h('div', null, h('p', { style: S.note }, t('sheet.empty')), bar);
			// Sheet tabs and the save bar sit below the grid, where Excel and the
			// built-in spreadsheet preview put them.
			return h('div', { style: S.workbook }, renderSheetTable(sheet, t, api), bar);
		}

		// ── media body ───────────────────────────────────────────────────────────
		const MEDIA_MIME = {
			mp4: 'video/mp4', m4v: 'video/mp4', webm: 'video/webm', ogv: 'video/ogg',
			mov: 'video/quicktime', avi: 'video/x-msvideo', mkv: 'video/x-matroska',
			mp3: 'audio/mpeg', m4a: 'audio/mp4', wav: 'audio/wav', aac: 'audio/aac',
			flac: 'audio/flac', ogg: 'audio/ogg', opus: 'audio/ogg', wma: 'audio/x-ms-wma',
		};
		const AUDIO_SUFFIXES = new Set(['mp3', 'm4a', 'wav', 'aac', 'flac', 'ogg', 'opus', 'wma']);

		function MediaBody(props) {
			const data = bytesOf(props);
			const t = props.t;
			const suffix = suffixOf(props.resourceAddress);
			const audio = AUDIO_SUFFIXES.has(suffix);
			const [url, setUrl] = React.useState(undefined);
			const [failed, setFailed] = React.useState(false);
			React.useEffect(() => {
				if (data === undefined) return undefined;
				const type = MEDIA_MIME[suffix] ?? (audio ? 'audio/mpeg' : 'video/mp4');
				const objectUrl = URL.createObjectURL(new Blob([data], { type }));
				setUrl(objectUrl);
				setFailed(false);
				report({ stage: 'media-opened', suffix });
				return () => { URL.revokeObjectURL(objectUrl); };
			}, [data, suffix, audio]);
			if (data === undefined) return h('p', { style: S.note }, t('empty'));
			if (failed) return h('p', { style: S.fail }, t('unsupported'));
			if (url === undefined) return h('p', { style: S.note }, t('loading'));
			return h('div', { style: { padding: '14px', display: 'flex', justifyContent: 'center' } },
				audio
					? h('audio', { src: url, controls: true, style: { width: '100%', maxWidth: '520px' }, onError: () => { setFailed(true); } })
					: h('video', {
						src: url,
						controls: true,
						style: { maxWidth: '100%', maxHeight: '100%', background: '#000' },
						onError: () => { setFailed(true); },
					}));
		}

		// ── archive body ─────────────────────────────────────────────────────────
		function ArchiveBody(props) {
			const data = bytesOf(props);
			const t = props.t;
			const [state, setState] = React.useState({ status: data === undefined ? 'empty' : 'loading' });
			React.useEffect(() => {
				if (data === undefined) {
					setState({ status: 'empty' });
					return undefined;
				}
				let alive = true;
				setState({ status: 'loading' });
				core.openZip(data).then((zip) => {
					if (!alive) return;
					const entries = zip.entries
						.filter((entry) => entry.name.endsWith('/') === false)
						.map((entry) => ({ name: entry.name, size: entry.size }))
						.sort((left, right) => left.name.localeCompare(right.name));
					setState({ status: 'ready', entries });
					report({ stage: 'archive-listed', entries: entries.length });
				}, (error) => {
					if (!alive) return;
					setState({ status: 'error', message: String((error && error.message) ?? error) });
				});
				return () => { alive = false; };
			}, [data]);
			if (state.status === 'loading') return h('p', { style: S.note }, t('loading'));
			if (state.status === 'empty') return h('p', { style: S.note }, t('empty'));
			if (state.status === 'error') return h('p', { style: S.fail }, t('failed', { message: state.message }));
			if (state.entries.length === 0) return h('p', { style: S.note }, t('empty'));
			return h('div', null,
				h('p', { style: S.note }, t('archive.count', { count: state.entries.length })),
				h('div', { style: S.scroll },
					h('table', { style: S.table },
						h('thead', null, h('tr', null,
							h('th', { style: S.colHead }, t('archive.name')),
							h('th', { style: S.colHead }, t('archive.size')))),
						h('tbody', null,
							...state.entries.slice(0, 2000).map((entry) => h('tr', { key: entry.name },
								h('td', { style: { ...S.cell, textAlign: 'left' } }, entry.name),
								h('td', { style: { ...S.cell, textAlign: 'right' } }, core.formatBytes(entry.size))))))));
		}

		// ── binary card ──────────────────────────────────────────────────────────
		function BinaryBody(props) {
			const data = bytesOf(props);
			const t = props.t;
			const suffix = suffixOf(props.resourceAddress);
			const kind = data === undefined ? '' : core.sniffKind(data);
			React.useEffect(() => {
				report({ stage: 'binary-card', suffix, kind });
			}, [suffix, kind]);
			if (data === undefined) return h('p', { style: S.note }, t('empty'));
			return h('div', null,
				h('div', { style: S.card },
					h('div', null, h('span', { style: S.key }, t('binary.size')), core.formatBytes(data.length)),
					h('div', null, h('span', { style: S.key }, t('binary.kind')), kind, suffix === '' ? '' : ` (.${suffix})`)),
				h('div', { style: { padding: '0 16px 14px' } },
					h('p', { style: { ...S.note, padding: '0 0 6px' } }, t('binary.head')),
					h('pre', { style: S.mono }, core.hexPreview(data, 512)),
					h('p', { style: { ...S.note, padding: '8px 0 0' } }, t('unsupported'))));
		}

		const BODIES = new Map([
			[ID_SPREADSHEET, SpreadsheetBody],
			[ID_MEDIA, MediaBody],
			[ID_ARCHIVE, ArchiveBody],
			[ID_BINARY, BinaryBody],
		]);

		const MEDIA_SUFFIXES = Object.keys(MEDIA_MIME);
		const ARCHIVE_SUFFIXES = ['zip'];
		const BINARY_SUFFIXES = [
			'7z', 'rar', 'gz', 'tgz', 'bz2', 'xz', 'zst', 'tar', 'jar',
			'exe', 'dll', 'so', 'dylib', 'bin', 'o', 'class', 'pyc', 'wasm',
			'ttf', 'otf', 'woff', 'woff2', 'eot',
			'dmg', 'iso', 'img', 'sqlite', 'db',
			'psd', 'ai', 'sketch', 'tif', 'tiff', 'heic', 'heif',
			'odt', 'ods', 'odp', 'pages', 'numbers', 'xlsb',
		];

		/** Register the extra renderers and their bodies. */
		function apply(ctx) {
			try {
				ctx.effect(() => ctx.locale.register(NS, { zh: DICT.zh, en: DICT.en }), 'preview-plus: dictionaries');
				const t = ctx.locale.bind(NS);
				const definitions = [
					{ id: ID_SPREADSHEET, extensions: ['xlsm', 'xltx', 'xltm'], title: t('spreadsheet.title') },
					{ id: ID_MEDIA, extensions: MEDIA_SUFFIXES, title: t('media.title') },
					{ id: ID_ARCHIVE, extensions: ARCHIVE_SUFFIXES, title: t('archive.title') },
					{ id: ID_BINARY, extensions: BINARY_SUFFIXES, title: t('binary.title') },
				];
				for (const definition of definitions) {
					if (definition.id === ID_SPREADSHEET) continue;
					const body = BODIES.get(definition.id);
					ctx.effect(() => ctx.documentPreviews.register({
						id: definition.id,
						extensions: definition.extensions,
						binaryExtensions: definition.extensions,
						priority: 'extension',
						title: () => definition.title,
						loading: 'bytes-complete',
						wrap: false,
					}), 'preview-plus: ' + definition.id);
					ctx.effect(() => ctx.slots.inject('sidebar.right.tab.document', () => ctx.slots.register({
						name: 'sidebar.right.tab.document',
						key: definition.id,
						locale: NS,
					}, (props) => h(Safe, { t: props.t }, h(body, props)))), 'preview-plus: body ' + definition.id);
				}

				// The workbook renderer steps aside whenever another implementation
				// claims its suffixes (Quire's editor does, once its table is widened),
				// and takes them back if that implementation goes away. Without this the
				// registry would pick whichever plugin registered first — a coin flip.
				const spreadsheet = definitions.find((definition) => definition.id === ID_SPREADSHEET);
				let spreadsheetDispose;
				let delegated;
				const syncSpreadsheet = () => {
					const claimed = ctx.documentPreviews.getSnapshot().some((other) => other.id !== ID_SPREADSHEET
						&& other.extensions.some((suffix) => spreadsheet.extensions.includes(String(suffix).toLowerCase())));
					if (claimed === delegated) return;
					delegated = claimed;
					if (claimed) {
						if (spreadsheetDispose !== undefined) {
							spreadsheetDispose();
							spreadsheetDispose = undefined;
						}
						report({ stage: 'spreadsheet-delegated' });
						return;
					}
					spreadsheetDispose = ctx.documentPreviews.register({
						id: ID_SPREADSHEET,
						extensions: spreadsheet.extensions,
						binaryExtensions: spreadsheet.extensions,
						priority: 'extension',
						title: () => spreadsheet.title,
						loading: 'bytes-complete',
						wrap: false,
					});
					report({ stage: 'spreadsheet-claimed' });
				};
				ctx.effect(() => ctx.slots.inject('sidebar.right.tab.document', () => ctx.slots.register({
					name: 'sidebar.right.tab.document',
					key: ID_SPREADSHEET,
					locale: NS,
				}, (props) => h(Safe, { t: props.t }, h(BODIES.get(ID_SPREADSHEET), props)))), 'preview-plus: spreadsheet body');
				ctx.effect(() => {
					const unsubscribe = ctx.documentPreviews.subscribe(syncSpreadsheet);
					syncSpreadsheet();
					return () => {
						unsubscribe();
						if (spreadsheetDispose !== undefined) spreadsheetDispose();
						spreadsheetDispose = undefined;
					};
				}, 'preview-plus: spreadsheet ownership');
				report({ stage: 'client-applied', version: VERSION });
				// One heartbeat on mount: GET /preview-plus/alive then reports whether
				// the browser half of this plugin is loaded at all.
				try {
					fetch('/preview-plus/alive', { method: 'POST', keepalive: true }).catch(() => {});
				} catch (error) {
					void error;
				}
			} catch (error) {
				report({ stage: 'client-apply-failed', message: String((error && error.message) ?? error) });
				throw error;
			}
		}

		return { inject: ['slots', 'locale', 'documentPreviews'], apply };
	},
});
